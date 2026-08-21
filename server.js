// server.js — ClassMate+ v3 — Full Featured
const express = require('express');
const Database = require('better-sqlite3');
const path = require('path');
const session = require('express-session');
const multer = require('multer');
const fs = require('fs');
const XLSX = require('xlsx');

const app = express();
const db = new Database('./database.db');
db.pragma('journal_mode = WAL');
db.pragma('synchronous = NORMAL');
db.pragma('foreign_keys = ON');

const port = 3000;
const normalizeText = (value) => String(value ?? '').trim();
const normalizeRegnum = (value) => normalizeText(value).toUpperCase();

// Statement cache to avoid compiling SQL statements repeatedly
const stmtCache = new Map();
function getStatement(sql) {
    let stmt = stmtCache.get(sql);
    if (!stmt) {
        stmt = db.prepare(sql);
        stmtCache.set(sql, stmt);
    }
    return stmt;
}

const uploadsDir = path.join(__dirname, 'uploads');
if (!fs.existsSync(uploadsDir)) fs.mkdirSync(uploadsDir);

const storage = multer.diskStorage({
    destination: (req, file, cb) => cb(null, uploadsDir),
    filename: (req, file, cb) => cb(null, file.fieldname + '-' + Date.now() + path.extname(file.originalname))
});
const upload = multer({ storage });
const syllabusStorage = multer.diskStorage({
    destination: (req, file, cb) => cb(null, uploadsDir),
    filename: (req, file, cb) => cb(null, 'syllabus-' + Date.now() + path.extname(file.originalname).toLowerCase())
});
const syllabusUpload = multer({
    storage: syllabusStorage,
    limits: { fileSize: 10 * 1024 * 1024 },
    fileFilter: (req, file, cb) => {
        const allowed = ['.png', '.jpg', '.jpeg', '.webp', '.xlsx', '.xls', '.csv'].includes(path.extname(file.originalname).toLowerCase());
        cb(allowed ? null : new Error('Only images, Excel, and CSV files are allowed'), allowed);
    }
});
const timetableUpload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: 5 * 1024 * 1024 },
    fileFilter: (req, file, cb) => {
        const allowed = ['.xlsx', '.xls', '.csv'].includes(path.extname(file.originalname).toLowerCase());
        cb(allowed ? null : new Error('Only .xlsx, .xls, and .csv timetable files are allowed'), allowed);
    }
});

// ─── Schema ───────────────────────────────────────────────────────────────────
db.exec(`
  CREATE TABLE IF NOT EXISTS signup (
    regnum TEXT PRIMARY KEY, sname TEXT, batch INTEGER, branch TEXT,
    semester INTEGER, email TEXT, mobileno INTEGER, password TEXT, type TEXT,
    profile_pic TEXT DEFAULT NULL, bio TEXT DEFAULT NULL, dark_mode INTEGER DEFAULT 0
  );
  CREATE TABLE IF NOT EXISTS assignment (
    sno INTEGER PRIMARY KEY AUTOINCREMENT, branch TEXT, semester INTEGER,
    course_code TEXT, course_name TEXT, title TEXT, content TEXT,
    dead_line TEXT, remarks TEXT, assigned_date TEXT
  );
  CREATE TABLE IF NOT EXISTS home_work (
    sno TEXT PRIMARY KEY, branch TEXT, semester TEXT, course_code TEXT,
    course_name TEXT, title TEXT, content TEXT, remarks TEXT, assigned_date TEXT
  );
  CREATE TABLE IF NOT EXISTS event (
    sno TEXT PRIMARY KEY, event_name TEXT, event_date TEXT, duration TEXT,
    type TEXT, staff_coardinator TEXT, circular_image TEXT
  );
  CREATE TABLE IF NOT EXISTS notes (
    sno TEXT PRIMARY KEY, branch TEXT, semester TEXT, course_code TEXT,
    course_name TEXT, title TEXT, material TEXT, uploaded_date TEXT
  );
  CREATE TABLE IF NOT EXISTS submissions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    regnum TEXT NOT NULL, item_type TEXT NOT NULL, item_sno TEXT NOT NULL,
    submitted_at TEXT NOT NULL,
    UNIQUE(regnum, item_type, item_sno)
  );
  CREATE TABLE IF NOT EXISTS announcements (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    faculty_regnum TEXT NOT NULL, faculty_name TEXT NOT NULL,
    title TEXT NOT NULL, body TEXT NOT NULL, priority TEXT DEFAULT 'normal',
    created_at TEXT NOT NULL, target_branch TEXT DEFAULT 'all', target_semester TEXT DEFAULT 'all'
  );
  CREATE TABLE IF NOT EXISTS announcement_reads (
    id INTEGER PRIMARY KEY AUTOINCREMENT, regnum TEXT NOT NULL, announcement_id INTEGER NOT NULL,
    UNIQUE(regnum, announcement_id)
  );
  CREATE TABLE IF NOT EXISTS comments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    item_type TEXT NOT NULL, item_sno TEXT NOT NULL,
    regnum TEXT NOT NULL, sname TEXT NOT NULL,
    body TEXT NOT NULL, created_at TEXT NOT NULL,
    parent_id INTEGER DEFAULT NULL
  );
  CREATE TABLE IF NOT EXISTS bookmarks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    regnum TEXT NOT NULL, item_type TEXT NOT NULL, item_sno TEXT NOT NULL,
    UNIQUE(regnum, item_type, item_sno)
  );
  CREATE TABLE IF NOT EXISTS attendance (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    regnum TEXT NOT NULL, branch TEXT, semester TEXT,
    course_code TEXT NOT NULL, course_name TEXT NOT NULL,
    total_classes INTEGER DEFAULT 0, attended INTEGER DEFAULT 0,
    updated_at TEXT,
    UNIQUE(regnum, course_code)
  );
  CREATE TABLE IF NOT EXISTS internal_marks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    regnum TEXT NOT NULL, branch TEXT, semester TEXT,
    course_code TEXT NOT NULL, course_name TEXT NOT NULL,
    test1 REAL DEFAULT 0, test2 REAL DEFAULT 0, test3 REAL DEFAULT 0,
    max_marks REAL DEFAULT 50, updated_at TEXT,
    UNIQUE(regnum, course_code)
  );
  CREATE TABLE IF NOT EXISTS exams (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    branch TEXT, semester TEXT,
    course_code TEXT, course_name TEXT,
    exam_type TEXT, exam_date TEXT, start_time TEXT,
    end_time TEXT, hall TEXT, max_marks REAL DEFAULT 100, remarks TEXT,
    created_by TEXT, created_at TEXT
  );
  CREATE TABLE IF NOT EXISTS student_file_submissions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    regnum TEXT NOT NULL, item_type TEXT NOT NULL, item_sno TEXT NOT NULL,
    filename TEXT NOT NULL, original_name TEXT NOT NULL,
    submitted_at TEXT NOT NULL, remarks TEXT
  );
  CREATE TABLE IF NOT EXISTS cgpa_entries (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    regnum TEXT NOT NULL,
    semester_label TEXT NOT NULL,
    gpa REAL NOT NULL,
    credits INTEGER DEFAULT 20,
    UNIQUE(regnum, semester_label)
  );
  CREATE TABLE IF NOT EXISTS attendance_courses (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    faculty_regnum TEXT NOT NULL,
    course_code TEXT NOT NULL,
    course_name TEXT NOT NULL,
    branch TEXT NOT NULL,
    semester TEXT NOT NULL,
    created_at TEXT,
    UNIQUE(faculty_regnum, course_code)
  );
  CREATE TABLE IF NOT EXISTS attendance_log (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    faculty_regnum TEXT NOT NULL,
    course_code TEXT NOT NULL,
    student_regnum TEXT NOT NULL,
    class_date TEXT NOT NULL,
    period INTEGER DEFAULT 1,
    status TEXT DEFAULT 'present',
    created_at TEXT,
    UNIQUE(faculty_regnum, course_code, student_regnum, class_date, period)
  );
    CREATE TABLE IF NOT EXISTS timetable_entries (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        branch TEXT NOT NULL,
        semester INTEGER NOT NULL,
        section TEXT DEFAULT 'all',
        day TEXT NOT NULL,
        period INTEGER NOT NULL,
        start_time TEXT,
        end_time TEXT,
        subject TEXT NOT NULL,
        subject_code TEXT,
        faculty TEXT,
        room TEXT,
        created_by TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        UNIQUE(branch, semester, section, day, period)
    );
    CREATE TABLE IF NOT EXISTS syllabus_entries (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        branch TEXT NOT NULL,
        semester INTEGER NOT NULL,
        course_code TEXT NOT NULL,
        course_name TEXT NOT NULL,
        category TEXT,
        course_type TEXT,
        credits REAL DEFAULT 0,
        hours_per_semester REAL DEFAULT 0,
        max_marks REAL DEFAULT 0,
        source_file TEXT,
        created_at TEXT NOT NULL,
        UNIQUE(branch, semester, course_code)
    );
    CREATE TABLE IF NOT EXISTS syllabus_documents (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        branch TEXT NOT NULL,
        semester INTEGER NOT NULL,
        course_code TEXT,
        course_name TEXT,
        filename TEXT NOT NULL,
        original_name TEXT NOT NULL,
        mime_type TEXT NOT NULL,
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL
    );

  -- Index setup for optimized querying
  CREATE INDEX IF NOT EXISTS idx_signup_branch_semester ON signup (branch, semester);
  CREATE INDEX IF NOT EXISTS idx_assignment_branch_semester ON assignment (branch, semester);
  CREATE INDEX IF NOT EXISTS idx_assignment_course ON assignment (course_code);
  CREATE INDEX IF NOT EXISTS idx_homework_branch_semester ON home_work (branch, semester);
  CREATE INDEX IF NOT EXISTS idx_homework_course ON home_work (course_code);
  CREATE INDEX IF NOT EXISTS idx_notes_branch_semester ON notes (branch, semester);
  CREATE INDEX IF NOT EXISTS idx_notes_course ON notes (course_code);
  CREATE INDEX IF NOT EXISTS idx_submissions_type_sno ON submissions (item_type, item_sno);
  CREATE INDEX IF NOT EXISTS idx_bookmarks_type_sno ON bookmarks (item_type, item_sno);
  CREATE INDEX IF NOT EXISTS idx_comments_item ON comments (item_type, item_sno);
  CREATE INDEX IF NOT EXISTS idx_comments_parent ON comments (parent_id);
  CREATE INDEX IF NOT EXISTS idx_announcements_target ON announcements (target_branch, target_semester);
  CREATE INDEX IF NOT EXISTS idx_announcement_reads_id ON announcement_reads (announcement_id);
  CREATE INDEX IF NOT EXISTS idx_attendance_log_course_faculty ON attendance_log (course_code, faculty_regnum);
  CREATE INDEX IF NOT EXISTS idx_attendance_log_student ON attendance_log (student_regnum);
  CREATE INDEX IF NOT EXISTS idx_attendance_courses_branch_semester ON attendance_courses (branch, semester);
  CREATE INDEX IF NOT EXISTS idx_exams_branch_semester ON exams (branch, semester);
  CREATE INDEX IF NOT EXISTS idx_file_submissions_item ON student_file_submissions (item_type, item_sno);
    CREATE INDEX IF NOT EXISTS idx_timetable_scope ON timetable_entries (branch, semester, section, day, period);
    CREATE INDEX IF NOT EXISTS idx_syllabus_scope ON syllabus_entries (branch, semester, course_code);
    CREATE INDEX IF NOT EXISTS idx_syllabus_documents_scope ON syllabus_documents (branch, semester, created_at);
`);

// Safe migrations
['profile_pic TEXT DEFAULT NULL', 'bio TEXT DEFAULT NULL', 'dark_mode INTEGER DEFAULT 0'].forEach(col => {
    try { db.exec(`ALTER TABLE signup ADD COLUMN ${col}`); } catch (e) { }
});
['course_code TEXT', 'course_name TEXT'].forEach(col => {
    try { db.exec(`ALTER TABLE syllabus_documents ADD COLUMN ${col}`); } catch (e) { }
});

// ─── Middleware ───────────────────────────────────────────────────────────────
app.use(express.urlencoded({ extended: true }));
app.use(express.json());
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));
app.use(express.static('public'));
app.use('/uploads', express.static(uploadsDir));
app.use(session({
    secret: 'myclass_v3_secret',
    resave: false, saveUninitialized: false,
    cookie: { maxAge: 1000 * 60 * 60 * 8 }
}));

// Global middleware: attach dark_mode, unread count, toast to every request
app.use((req, res, next) => {
    if (req.session.user) {
        const u = getStatement('SELECT dark_mode, profile_pic FROM signup WHERE regnum=?').get(req.session.user.regnum);
        req.session.user.dark_mode = u ? u.dark_mode : 0;
        req.session.user.profile_pic = u ? u.profile_pic : null;
        const unread = getStatement(`
            SELECT COUNT(*) as c FROM announcements a
            WHERE (a.target_branch='all' OR a.target_branch=?)
              AND (a.target_semester='all' OR a.target_semester=?)
              AND a.id NOT IN (SELECT announcement_id FROM announcement_reads WHERE regnum=?)
        `).get(req.session.user.branch, String(req.session.user.semester), req.session.user.regnum);
        req.session.user.unread_ann = unread ? unread.c : 0;
    }
    // Pass flash then clear
    res.locals.toast = req.session.toast || null;
    req.session.toast = null;
    next();
});

function flash(req, type, msg) { req.session.toast = { type, msg }; }

function isLoggedIn(req, res, next) {
    if (req.session.user) return next();
    res.redirect('/login');
}
function isFaculty(req, res, next) {
    if (req.session.user?.type === 'faculty') return next();
    res.status(403).send('Faculty only');
}
function getSubmittedSet(regnum, item_type) {
    return new Set(getStatement('SELECT item_sno FROM submissions WHERE regnum=? AND item_type=?').all(regnum, item_type).map(r => String(r.item_sno)));
}
function getActiveSubmittedSet(regnum, item_type, branch, semester) {
    const sem = String(semester);
    const sql = item_type === 'assignment'
        ? `SELECT s.item_sno
           FROM submissions s
           JOIN assignment a ON a.sno = CAST(s.item_sno AS INTEGER)
           WHERE s.regnum=? AND s.item_type=? AND a.branch=? AND a.semester=?`
        : `SELECT s.item_sno
           FROM submissions s
           JOIN home_work h ON h.sno = s.item_sno
           WHERE s.regnum=? AND s.item_type=? AND h.branch=? AND h.semester=?`;
    return new Set(getStatement(sql).all(regnum, item_type, branch, item_type === 'assignment' ? semester : sem).map(r => String(r.item_sno)));
}
function getBookmarkSet(regnum, item_type) {
    return new Set(getStatement('SELECT item_sno FROM bookmarks WHERE regnum=? AND item_type=?').all(regnum, item_type).map(r => String(r.item_sno)));
}
function getFacultyCourseOptions(regnum) {
    return getStatement(`
        SELECT course_code, course_name, branch, semester
        FROM attendance_courses
        WHERE UPPER(faculty_regnum)=UPPER(?)
        ORDER BY CAST(semester AS INTEGER), branch, course_name
    `).all(regnum);
}

const timetableDays = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const normalizeDay = (value) => {
    const day = normalizeText(value).toLowerCase();
    return timetableDays.find(item => item.toLowerCase() === day) || null;
};
const parsePeriod = (value) => {
    const match = String(value ?? '').match(/\d+/);
    const period = match ? parseInt(match[0], 10) : NaN;
    return Number.isInteger(period) && period >= 1 && period <= 12 ? period : null;
};
const timetableUploadMiddleware = (req, res, next) => timetableUpload.single('timetable_file')(req, res, (error) => {
    if (error) {
        flash(req, 'error', error.message);
        return res.redirect('/time_table');
    }
    next();
});
function timetableRowsFromWorkbook(buffer) {
    const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: false });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    if (!sheet) throw new Error('The workbook has no worksheet');
    const rawRows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    if (!rawRows.length) throw new Error('The timetable file has no data rows');
    const aliases = {
        branch: ['branch', 'department'], semester: ['semester', 'sem'], section: ['section', 'class'],
        day: ['day'], period: ['period', 'slot'], start_time: ['starttime', 'start time'],
        end_time: ['endtime', 'end time'], subject: ['subject', 'course', 'course name'],
        subject_code: ['subjectcode', 'subject code', 'coursecode', 'course code'],
        faculty: ['faculty', 'teacher'], room: ['room', 'classroom']
    };
    const keyFor = (key) => String(key).toLowerCase().replace(/[_.-]/g, ' ').replace(/\s+/g, ' ').trim();
    const findValue = (row, names) => {
        const entry = Object.entries(row).find(([key]) => names.includes(keyFor(key)));
        return entry ? entry[1] : '';
    };
    const missing = ['branch', 'semester', 'day', 'period', 'subject'].filter(required => !Object.keys(rawRows[0]).some(key => aliases[required].includes(keyFor(key))));
    if (missing.length) throw new Error(`Missing required columns: ${missing.join(', ')}`);
    const rows = rawRows.map((row, index) => {
        const semester = parseInt(findValue(row, aliases.semester), 10);
        const period = parsePeriod(findValue(row, aliases.period));
        const day = normalizeDay(findValue(row, aliases.day));
        const result = {
            rowNumber: index + 2,
            branch: normalizeText(findValue(row, aliases.branch)).toUpperCase(),
            semester,
            section: normalizeText(findValue(row, aliases.section)).toUpperCase() || 'all',
            day,
            period,
            start_time: normalizeText(findValue(row, aliases.start_time)),
            end_time: normalizeText(findValue(row, aliases.end_time)),
            subject: normalizeText(findValue(row, aliases.subject)),
            subject_code: normalizeText(findValue(row, aliases.subject_code)).toUpperCase(),
            faculty: normalizeText(findValue(row, aliases.faculty)),
            room: normalizeText(findValue(row, aliases.room))
        };
        const errors = [];
        if (!result.branch) errors.push('branch is empty');
        if (!Number.isInteger(result.semester) || result.semester < 1 || result.semester > 10) errors.push('semester must be 1-10');
        if (!result.day) errors.push('day is invalid');
        if (!result.period) errors.push('period must be 1-12');
        if (!result.subject) errors.push('subject is empty');
        if (errors.length) throw new Error(`Row ${result.rowNumber}: ${errors.join(', ')}`);
        return result;
    });
    return rows;
}
function timetableConflict(rows) {
    const seenFaculty = new Set();
    const seenRooms = new Set();
    for (const row of rows) {
        const scope = `${row.day}|${row.period}`;
        if (row.faculty) {
            const key = `${row.faculty.toUpperCase()}|${scope}`;
            if (seenFaculty.has(key)) return `Faculty conflict for ${row.faculty} on ${row.day}, period ${row.period}`;
            seenFaculty.add(key);
        }
        if (row.room) {
            const key = `${row.room.toUpperCase()}|${scope}`;
            if (seenRooms.has(key)) return `Room conflict for ${row.room} on ${row.day}, period ${row.period}`;
            seenRooms.add(key);
        }
    }
    return null;
}

// ─── AUTH ─────────────────────────────────────────────────────────────────────
app.get('/', (req, res) => res.render('homepage'));
app.get('/signup', (req, res) => res.render('signup', { errors: [] }));
app.post('/signup', (req, res) => {
    const { regnum, sname, batch, branch, semester, email, mobileno, password, type } = req.body;
    const cleanRegnum = normalizeRegnum(regnum);
    const cleanBranch = branch ? branch.trim().toUpperCase() : null;
    const cleanSemester = semester ? parseInt(semester, 10) : null;
    try {
        getStatement(`INSERT INTO signup (regnum,sname,batch,branch,semester,email,mobileno,password,type) VALUES (?,?,?,?,?,?,?,?,?)`)
            .run(cleanRegnum, sname, batch, cleanBranch, cleanSemester, email, mobileno, password, type);
        flash(req, 'success', 'Account created! Please log in.');
        res.redirect('/login');
    } catch (err) {
        res.render('signup', { errors: [err.message.includes('UNIQUE') ? 'Register number already exists' : err.message] });
    }
});
app.get('/login', (req, res) => res.render('login', { errors: [] }));
app.post('/login', (req, res) => {
    const { regnum, password } = req.body;
    if (!regnum || !password) return res.render('login', { errors: ['All fields required'] });
    const cleanRegnum = normalizeRegnum(regnum);
    const user = getStatement('SELECT * FROM signup WHERE UPPER(regnum)=? AND password=?').get(cleanRegnum, password);
    if (user) {
        req.session.user = { regnum: normalizeRegnum(user.regnum), sname: user.sname, branch: user.branch, semester: user.semester, type: user.type, profile_pic: user.profile_pic || null, dark_mode: user.dark_mode || 0 };
        flash(req, 'success', `Welcome back, ${user.sname}!`);
        return res.redirect('/collegedashboard1');
    }
    res.render('login', { errors: ['Invalid credentials'] });
});
app.get('/logout', (req, res) => { req.session.destroy(); res.redirect('/login'); });

// ─── DASHBOARD ────────────────────────────────────────────────────────────────
app.get('/collegedashboard1', isLoggedIn, (req, res) => {
    const { regnum } = req.session.user;
    const facultyScopes = req.session.user.type === 'faculty' ? getStatement(`
        SELECT DISTINCT branch, CAST(semester AS INTEGER) AS semester
        FROM attendance_courses
        WHERE UPPER(faculty_regnum)=UPPER(?)
        ORDER BY branch, semester
    `).all(regnum) : [];
    const availableBranches = [...new Set(facultyScopes.map(scope => normalizeText(scope.branch).toUpperCase()))];
    const requestedBranch = normalizeText(req.query.branch).toUpperCase();
    const requestedSemester = parseInt(req.query.semester, 10);
    const defaultBranch = normalizeText(req.session.user.branch).toUpperCase() || availableBranches[0] || '';
    const branch = req.session.user.type === 'faculty' && availableBranches.includes(requestedBranch) ? requestedBranch : defaultBranch;
    const semesterOptions = facultyScopes.filter(scope => normalizeText(scope.branch).toUpperCase() === branch);
    const availableSemesters = [...new Set(semesterOptions.map(scope => Number(scope.semester)))].sort((a, b) => a - b);
    const semester = req.session.user.type === 'faculty' && availableSemesters.includes(requestedSemester)
        ? requestedSemester
        : (availableSemesters.includes(Number(req.session.user.semester)) ? Number(req.session.user.semester) : (availableSemesters[0] || Number(req.session.user.semester)));
    const today = new Date().toISOString().split('T')[0];
    const nextWeek = new Date(Date.now() + 7 * 864e5).toISOString().split('T')[0];

    const tA = getStatement('SELECT COUNT(*) as c FROM assignment WHERE branch=? AND semester=?').get(branch, semester).c;
    const tN = getStatement('SELECT COUNT(*) as c FROM notes WHERE branch=? AND semester=?').get(branch, semester).c;
    const tE = getStatement('SELECT COUNT(*) as c FROM event').get().c;
    const tHW = getStatement('SELECT COUNT(*) as c FROM home_work WHERE branch=? AND semester=?').get(branch, String(semester)).c;
    const tSub = getStatement(`
        SELECT COUNT(*) as c
        FROM submissions s
        LEFT JOIN assignment a ON s.item_type='assignment' AND a.sno = CAST(s.item_sno AS INTEGER)
        LEFT JOIN home_work h ON s.item_type='homework' AND h.sno = s.item_sno
        LEFT JOIN notes n ON s.item_type='notes' AND n.sno = s.item_sno
        WHERE s.regnum=? AND (
            (s.item_type='assignment' AND a.branch=? AND a.semester=?) OR
            (s.item_type='homework' AND h.branch=? AND h.semester=?) OR
            (s.item_type='notes' AND n.branch=? AND n.semester=?)
        )
    `).get(regnum, branch, semester, branch, semester, branch, semester).c;
    const sA = getStatement(`
        SELECT COUNT(*) as c
        FROM submissions s
        JOIN assignment a ON a.sno = CAST(s.item_sno AS INTEGER)
        WHERE s.regnum=? AND s.item_type='assignment' AND a.branch=? AND a.semester=?
    `).get(regnum, branch, semester).c;
    const sHW = getStatement(`
        SELECT COUNT(*) as c
        FROM submissions s
        JOIN home_work h ON h.sno = s.item_sno
        WHERE s.regnum=? AND s.item_type='homework' AND h.branch=? AND h.semester=?
    `).get(regnum, branch, String(semester)).c;

    const submittedAssignments = getActiveSubmittedSet(regnum, 'assignment', branch, semester);
    const submittedHomework = getActiveSubmittedSet(regnum, 'homework', branch, semester);
    const submittedNotes = getSubmittedSet(regnum, 'notes');

    const dueSoon = getStatement("SELECT * FROM assignment WHERE branch=? AND semester=? AND dead_line BETWEEN ? AND ? ORDER BY dead_line ASC").all(branch, semester, today, nextWeek);
    const upcoming = getStatement("SELECT * FROM event WHERE event_date >= ? ORDER BY event_date ASC LIMIT 4").all(today);
    const recentNotes = getStatement('SELECT * FROM notes WHERE branch=? AND semester=? ORDER BY uploaded_date DESC LIMIT 4').all(branch, semester);
    const recentHW = getStatement('SELECT * FROM home_work WHERE branch=? AND semester=? ORDER BY assigned_date DESC LIMIT 4').all(branch, semester);
    const announcements = getStatement(`
        SELECT a.*, CASE WHEN ar.id IS NOT NULL THEN 1 ELSE 0 END as is_read
        FROM announcements a LEFT JOIN announcement_reads ar ON a.id=ar.announcement_id AND ar.regnum=?
        WHERE (a.target_branch='all' OR a.target_branch=?) AND (a.target_semester='all' OR a.target_semester=?)
        ORDER BY a.created_at DESC LIMIT 3
    `).all(regnum, branch, String(semester));

    // Faculty: per-assignment submission stats
    let assignmentStats = [];
    if (req.session.user.type === 'faculty') {
        const allAssignments = getStatement('SELECT * FROM assignment WHERE branch=? AND semester=? ORDER BY assigned_date DESC LIMIT 5').all(branch, semester);
        const totalStudents = getStatement("SELECT COUNT(*) as c FROM signup WHERE type='student' AND branch=? AND semester=?").get(branch, semester).c;
        assignmentStats = allAssignments.map(a => ({
            ...a,
            subCount: getStatement("SELECT COUNT(*) as c FROM submissions WHERE item_type='assignment' AND item_sno=?").get(String(a.sno)).c,
            total: totalStudents
        }));
    }

    const daysUntil = (dateStr) => Math.ceil((new Date(dateStr) - new Date()) / 864e5);
    res.render('collegedashboard1', {
        user: req.session.user,
        // short aliases kept for backward compat
        tA, tN, tE, tHW, tSub, sA, sHW,
        // long names used by collegedashboard1.ejs
        totalAssignments: tA,
        totalNotes: tN,
        totalEvents: tE,
        totalHomework: tHW,
        totalSubmitted: tSub,
        submittedAssignCount: sA,
        submittedHWCount: sHW,
        submittedAssignments, submittedHomework, submittedNotes,
        dueSoon,
        upcomingEvents: upcoming,
        recentNotes, recentHW, announcements, assignmentStats,
        daysUntil,
        selectedBranch: branch,
        selectedSemester: semester,
        availableBranches,
        availableSemesters,
        exams: getStatement(`SELECT * FROM exams WHERE (branch=? OR branch='all') AND (semester=? OR semester='all') ORDER BY exam_date ASC`).all(branch, String(semester))
    });
});

// ─── ANNOUNCEMENTS ────────────────────────────────────────────────────────────
app.get('/announcements', isLoggedIn, (req, res) => {
    const { branch, semester, regnum } = req.session.user;
    const announcements = getStatement(`
        SELECT a.*, CASE WHEN ar.id IS NOT NULL THEN 1 ELSE 0 END as is_read
        FROM announcements a LEFT JOIN announcement_reads ar ON a.id=ar.announcement_id AND ar.regnum=?
        WHERE (a.target_branch='all' OR a.target_branch=?) AND (a.target_semester='all' OR a.target_semester=?)
        ORDER BY a.created_at DESC
    `).all(regnum, branch, String(semester));
    res.render('announcements', { user: req.session.user, announcements });
});
app.post('/announcements', isLoggedIn, isFaculty, (req, res) => {
    const { title, body, priority, target_branch, target_semester } = req.body;
    if (!title || !body) return res.status(400).send('Title and body required');
    getStatement(`INSERT INTO announcements (faculty_regnum,faculty_name,title,body,priority,created_at,target_branch,target_semester) VALUES (?,?,?,?,?,?,?,?)`)
        .run(req.session.user.regnum, req.session.user.sname, title, body, priority || 'normal', new Date().toISOString(), target_branch || 'all', target_semester || 'all');
    flash(req, 'success', 'Announcement posted!');
    res.redirect('/announcements');
});
app.post('/announcements/read/:id', isLoggedIn, (req, res) => {
    getStatement('INSERT OR IGNORE INTO announcement_reads (regnum,announcement_id) VALUES (?,?)').run(req.session.user.regnum, req.params.id);
    res.redirect('/announcements');
});
app.post('/announcements/read-all', isLoggedIn, (req, res) => {
    const { branch, semester, regnum } = req.session.user;
    const all = getStatement(`SELECT id FROM announcements WHERE (target_branch='all' OR target_branch=?) AND (target_semester='all' OR target_semester=?)`).all(branch, String(semester));
    all.forEach(a => { try { getStatement('INSERT OR IGNORE INTO announcement_reads (regnum,announcement_id) VALUES (?,?)').run(regnum, a.id); } catch (e) { } });
    flash(req, 'success', 'All announcements marked as read');
    res.redirect('/announcements');
});
app.post('/announcements/delete/:id', isLoggedIn, isFaculty, (req, res) => {
    getStatement('DELETE FROM announcements WHERE id=?').run(req.params.id);
    getStatement('DELETE FROM announcement_reads WHERE announcement_id=?').run(req.params.id);
    flash(req, 'success', 'Announcement deleted');
    res.redirect('/announcements');
});

// ─── COMMENTS ─────────────────────────────────────────────────────────────────
app.post('/comments/:type/:sno', isLoggedIn, (req, res) => {
    const { body, parent_id } = req.body;
    const { type, sno } = req.params;
    if (!body || !body.trim()) { flash(req, 'error', 'Comment cannot be empty'); }
    else {
        getStatement(`INSERT INTO comments (item_type,item_sno,regnum,sname,body,created_at,parent_id) VALUES (?,?,?,?,?,?,?)`)
            .run(type, sno, req.session.user.regnum, req.session.user.sname, body.trim(), new Date().toISOString(), parent_id || null);
        flash(req, 'success', 'Comment posted');
    }
    const back = req.headers.referer || `/${type === 'assignment' ? 'assignment' : 'home_work'}`;
    res.redirect(back);
});
app.post('/comments/delete/:id', isLoggedIn, (req, res) => {
    const comment = getStatement('SELECT * FROM comments WHERE id=?').get(req.params.id);
    if (comment && (comment.regnum === req.session.user.regnum || req.session.user.type === 'faculty')) {
        getStatement('DELETE FROM comments WHERE id=? OR parent_id=?').run(req.params.id, req.params.id);
        flash(req, 'success', 'Comment deleted');
    }
    res.redirect(req.headers.referer || '/collegedashboard1');
});

// ─── BOOKMARKS ────────────────────────────────────────────────────────────────
app.post('/bookmark/:type/:sno', isLoggedIn, (req, res) => {
    const { type, sno } = req.params;
    const existing = getStatement('SELECT id FROM bookmarks WHERE regnum=? AND item_type=? AND item_sno=?').get(req.session.user.regnum, type, sno);
    if (existing) {
        getStatement('DELETE FROM bookmarks WHERE id=?').run(existing.id);
        flash(req, 'info', 'Bookmark removed');
    } else {
        getStatement('INSERT OR IGNORE INTO bookmarks (regnum,item_type,item_sno) VALUES (?,?,?)').run(req.session.user.regnum, type, sno);
        flash(req, 'success', 'Bookmarked!');
    }
    res.redirect(req.headers.referer || '/collegedashboard1');
});
app.get('/bookmarks', isLoggedIn, (req, res) => {
    const regnum = req.session.user.regnum;
    const bkAssignments = getStatement(`SELECT a.*, 'assignment' as btype FROM assignment a JOIN bookmarks b ON b.item_sno=CAST(a.sno AS TEXT) WHERE b.regnum=? AND b.item_type='assignment'`).all(regnum);
    const bkNotes = getStatement(`SELECT n.*, 'notes' as btype FROM notes n JOIN bookmarks b ON b.item_sno=n.sno WHERE b.regnum=? AND b.item_type='notes'`).all(regnum);
    const bkHW = getStatement(`SELECT h.*, 'homework' as btype FROM home_work h JOIN bookmarks b ON b.item_sno=h.sno WHERE b.regnum=? AND b.item_type='homework'`).all(regnum);
    res.render('bookmarks', { user: req.session.user, bkAssignments, bkNotes, bkHW });
});

// ─── LEADERBOARD ─────────────────────────────────────────────────────────────
app.get('/leaderboard', isLoggedIn, (req, res) => {
    const { branch, semester } = req.session.user;
    const totalAssignments = getStatement('SELECT COUNT(*) as c FROM assignment WHERE branch=? AND semester=?').get(branch, semester).c;
    const totalHW = getStatement('SELECT COUNT(*) as c FROM home_work WHERE branch=? AND semester=?').get(branch, semester).c;
    const total = totalAssignments + totalHW;
    const students = getStatement(`
        SELECT u.regnum, u.sname,
               COUNT(CASE WHEN s.item_type='assignment' THEN 1 END) as assign_sub,
               COUNT(CASE WHEN s.item_type='homework' THEN 1 END)   as hw_sub,
               COUNT(s.id) as total_sub
        FROM signup u
        LEFT JOIN submissions s ON s.regnum=u.regnum
        WHERE u.type='student' AND u.branch=? AND u.semester=?
        GROUP BY u.regnum ORDER BY total_sub DESC LIMIT 20
    `).all(branch, semester);
    res.render('leaderboard', { user: req.session.user, students, total, totalAssignments, totalHW });
});

// ─── PROFILE ─────────────────────────────────────────────────────────────────
app.get('/profile', isLoggedIn, (req, res) => {
    const profile = getStatement('SELECT * FROM signup WHERE regnum=?').get(req.session.user.regnum);
    const stats = {
        assignments: getStatement("SELECT COUNT(*) as c FROM submissions WHERE regnum=? AND item_type='assignment'").get(req.session.user.regnum).c,
        homework: getStatement("SELECT COUNT(*) as c FROM submissions WHERE regnum=? AND item_type='homework'").get(req.session.user.regnum).c,
        notes: getStatement("SELECT COUNT(*) as c FROM submissions WHERE regnum=? AND item_type='notes'").get(req.session.user.regnum).c,
        bookmarks: getStatement("SELECT COUNT(*) as c FROM bookmarks WHERE regnum=?").get(req.session.user.regnum).c,
        comments: getStatement("SELECT COUNT(*) as c FROM comments WHERE regnum=?").get(req.session.user.regnum).c,
    };
    const recentActivity = getStatement(`SELECT * FROM submissions WHERE regnum=? ORDER BY submitted_at DESC LIMIT 5`).all(req.session.user.regnum);
    res.render('profile', { user: req.session.user, profile, stats, recentActivity });
});
app.post('/profile/update', isLoggedIn, upload.single('profile_pic'), (req, res) => {
    const { sname, email, mobileno, bio } = req.body;
    const pic = req.file ? req.file.filename : null;
    const q = pic
        ? 'UPDATE signup SET sname=?,email=?,mobileno=?,bio=?,profile_pic=? WHERE regnum=?'
        : 'UPDATE signup SET sname=?,email=?,mobileno=?,bio=? WHERE regnum=?';
    const params = pic ? [sname, email, mobileno, bio, pic, req.session.user.regnum] : [sname, email, mobileno, bio, req.session.user.regnum];
    getStatement(q).run(...params);
    req.session.user.sname = sname;
    if (pic) req.session.user.profile_pic = pic;
    flash(req, 'success', 'Profile updated!');
    res.redirect('/profile');
});
app.post('/profile/change-password', isLoggedIn, (req, res) => {
    const { old_password, new_password, confirm_password } = req.body;
    const user = getStatement('SELECT * FROM signup WHERE regnum=?').get(req.session.user.regnum);
    if (user.password !== old_password) { flash(req, 'error', 'Current password is incorrect'); return res.redirect('/profile'); }
    if (new_password !== confirm_password) { flash(req, 'error', 'Passwords do not match'); return res.redirect('/profile'); }
    if (new_password.length < 6) { flash(req, 'error', 'Password must be at least 6 characters'); return res.redirect('/profile'); }
    getStatement('UPDATE signup SET password=? WHERE regnum=?').run(new_password, req.session.user.regnum);
    flash(req, 'success', 'Password changed successfully!');
    res.redirect('/profile');
});
app.post('/profile/toggle-dark', isLoggedIn, (req, res) => {
    const next = (req.session.user.dark_mode || 0) ? 0 : 1;
    getStatement('UPDATE signup SET dark_mode=? WHERE regnum=?').run(next, req.session.user.regnum);
    req.session.user.dark_mode = next;
    res.json({ dark_mode: next });
});

// ─── NOTES ───────────────────────────────────────────────────────────────────
app.get('/notes', isLoggedIn, (req, res) => {
    const { search, course } = req.query;
    const { branch, semester } = req.session.user;
    let q = 'SELECT * FROM notes WHERE branch=? AND semester=?'; const p = [branch, String(semester)];
    if (search) { q += ' AND (title LIKE ? OR course_name LIKE ? OR course_code LIKE ?)'; p.push(`%${search}%`, `%${search}%`, `%${search}%`); }
    if (course) { q += ' AND course_code=?'; p.push(course); }
    q += ' ORDER BY uploaded_date DESC';
    const notes = getStatement(q).all(...p);
    const courses = getStatement('SELECT DISTINCT course_code, course_name FROM notes WHERE branch=? AND semester=? ORDER BY course_name').all(branch, String(semester));
    const submittedNotes = getSubmittedSet(req.session.user.regnum, 'notes');
    const bookmarkedNotes = getBookmarkSet(req.session.user.regnum, 'notes');
    const comments = getStatement("SELECT * FROM comments WHERE item_type='notes' ORDER BY created_at DESC").all();
    res.render('notes', { user: req.session.user, notes, submittedNotes, bookmarkedNotes, courses, courseOptions: req.session.user.type === 'faculty' ? getFacultyCourseOptions(req.session.user.regnum) : [], comments, search: search || '', course: course || '' });
});
app.post('/notes', isLoggedIn, isFaculty, upload.single('material'), (req, res) => {
    const { branch, semester, course_code, course_name, title, uploaded_date } = req.body;
    const f = req.file ? req.file.filename : null;
    if (!branch || !semester || !course_code || !course_name || !title || !f) { flash(req, 'error', 'All fields required'); return res.redirect('/notes'); }
    const cleanBranch = branch ? branch.trim().toUpperCase() : null;
    const cleanSemester = semester ? String(parseInt(semester, 10)) : null;
    const course = getStatement('SELECT course_name FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?) AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)').get(req.session.user.regnum, course_code, cleanBranch, cleanSemester);
    if (!course) { flash(req, 'error', 'Select a course assigned to you for this branch and semester'); return res.redirect('/notes'); }
    getStatement(`INSERT INTO notes (sno,branch,semester,course_code,course_name,title,material,uploaded_date) VALUES (?,?,?,?,?,?,?,?)`)
        .run(Date.now().toString(), cleanBranch, cleanSemester, course_code, course.course_name, title, f, uploaded_date);
    flash(req, 'success', 'Notes uploaded!');
    res.redirect('/notes');
});
app.post('/notes/delete/:sno', isLoggedIn, isFaculty, (req, res) => {
    getStatement('DELETE FROM notes WHERE sno=?').run(req.params.sno);
    getStatement("DELETE FROM submissions WHERE item_type='notes' AND item_sno=?").run(req.params.sno);
    getStatement("DELETE FROM bookmarks WHERE item_type='notes' AND item_sno=?").run(req.params.sno);
    flash(req, 'success', 'Notes deleted');
    res.redirect('/notes');
});
app.post('/notes/edit/:sno', isLoggedIn, isFaculty, upload.single('material'), (req, res) => {
    const existing = getStatement('SELECT * FROM notes WHERE sno=?').get(req.params.sno);
    if (!existing) { flash(req, 'error', 'Note not found'); return res.redirect('/notes'); }
    const { branch, semester, course_code, course_name, title, uploaded_date } = req.body;
    const fileName = req.file ? req.file.filename : existing.material;
    if (!branch || !semester || !course_code || !course_name || !title || !fileName) { flash(req, 'error', 'All fields required'); return res.redirect('/notes'); }
    const cleanBranch = branch ? branch.trim().toUpperCase() : null;
    const cleanSemester = semester ? String(parseInt(semester, 10)) : null;
    const course = getStatement('SELECT course_name FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?) AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)').get(req.session.user.regnum, course_code, cleanBranch, cleanSemester);
    if (!course) { flash(req, 'error', 'Select a course assigned to you for this branch and semester'); return res.redirect('/notes'); }
    getStatement(`UPDATE notes SET branch=?, semester=?, course_code=?, course_name=?, title=?, material=?, uploaded_date=? WHERE sno=?`)
        .run(cleanBranch, cleanSemester, course_code, course.course_name, title, fileName, uploaded_date, req.params.sno);
    if (req.file && existing.material && existing.material !== fileName) {
        const oldPath = path.join(uploadsDir, existing.material);
        if (fs.existsSync(oldPath)) fs.unlinkSync(oldPath);
    }
    flash(req, 'success', 'Notes updated!');
    res.redirect('/notes');
});
app.post('/notes/submit/:sno', isLoggedIn, (req, res) => { getStatement(`INSERT OR IGNORE INTO submissions (regnum,item_type,item_sno,submitted_at) VALUES (?,'notes',?,?)`).run(req.session.user.regnum, req.params.sno, new Date().toISOString()); flash(req, 'success', 'Marked as read!'); res.redirect('/notes'); });
app.post('/notes/unsubmit/:sno', isLoggedIn, (req, res) => { getStatement("DELETE FROM submissions WHERE regnum=? AND item_type='notes' AND item_sno=?").run(req.session.user.regnum, req.params.sno); flash(req, 'info', 'Marked as unread'); res.redirect('/notes'); });

// ─── ASSIGNMENTS ──────────────────────────────────────────────────────────────
app.get('/assignment', isLoggedIn, (req, res) => {
    const { search, course, status, sort } = req.query;
    const { branch, semester, regnum } = req.session.user;
    const submittedAssignments = getSubmittedSet(regnum, 'assignment');
    const bookmarkedAssignments = getBookmarkSet(regnum, 'assignment');
    const today = new Date().toISOString().split('T')[0];
    let q = 'SELECT * FROM assignment WHERE branch=? AND semester=?'; const p = [branch, semester];
    if (search) { q += ' AND (title LIKE ? OR course_name LIKE ? OR course_code LIKE ?)'; p.push(`%${search}%`, `%${search}%`, `%${search}%`); }
    if (course) { q += ' AND course_code=?'; p.push(course); }
    q += ` ORDER BY ${sort === 'deadline' ? 'dead_line' : 'assigned_date'} DESC`;
    let assignments = getStatement(q).all(...p);
    if (status === 'submitted') assignments = assignments.filter(a => submittedAssignments.has(String(a.sno)));
    else if (status === 'pending') assignments = assignments.filter(a => !submittedAssignments.has(String(a.sno)));
    else if (status === 'overdue') assignments = assignments.filter(a => !submittedAssignments.has(String(a.sno)) && a.dead_line < today);
    else if (status === 'bookmarked') assignments = assignments.filter(a => bookmarkedAssignments.has(String(a.sno)));
    const courses = getStatement('SELECT DISTINCT course_code, course_name FROM assignment WHERE branch=? AND semester=? ORDER BY course_name').all(branch, semester);
    const comments = getStatement("SELECT * FROM comments WHERE item_type='assignment' ORDER BY created_at ASC").all();
    const daysUntil = (dateStr) => Math.ceil((new Date(dateStr) - new Date()) / 864e5);
    res.render('assignment', { user: req.session.user, assignments, submittedAssignments, bookmarkedAssignments, courses, courseOptions: req.session.user.type === 'faculty' ? getFacultyCourseOptions(req.session.user.regnum) : [], comments, daysUntil, search: search || '', course: course || '', status: status || '', sort: sort || '' });
});
app.post('/assignment', isLoggedIn, isFaculty, upload.single('content'), (req, res) => {
    const { branch, semester, course_code, course_name, title, dead_line, remarks, assigned_date } = req.body;
    const content = req.file ? req.file.filename : null;
    if (!branch || !semester || !course_code || !course_name || !title || !dead_line || !assigned_date || !content) { flash(req, 'error', 'All fields required'); return res.redirect('/assignment'); }
    const cleanBranch = branch ? branch.trim().toUpperCase() : null;
    const cleanSemester = semester ? parseInt(semester, 10) : null;
    const assignedCourse = getStatement('SELECT course_name FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?) AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)').get(req.session.user.regnum, course_code, cleanBranch, cleanSemester);
    if (!assignedCourse) { flash(req, 'error', 'Select a course assigned to you for this branch and semester'); return res.redirect('/assignment'); }
    getStatement(`INSERT INTO assignment (branch,semester,course_code,course_name,title,content,dead_line,remarks,assigned_date) VALUES (?,?,?,?,?,?,?,?,?)`)
        .run(cleanBranch, cleanSemester, course_code, assignedCourse.course_name, title, content, dead_line, remarks, assigned_date);
    flash(req, 'success', 'Assignment uploaded!');
    res.redirect('/assignment');
});
app.post('/assignment/delete/:sno', isLoggedIn, isFaculty, (req, res) => {
    getStatement('DELETE FROM assignment WHERE sno=?').run(req.params.sno);
    getStatement("DELETE FROM submissions WHERE item_type='assignment' AND item_sno=?").run(req.params.sno);
    getStatement("DELETE FROM bookmarks WHERE item_type='assignment' AND item_sno=?").run(req.params.sno);
    getStatement("DELETE FROM comments WHERE item_type='assignment' AND item_sno=?").run(req.params.sno);
    flash(req, 'success', 'Assignment deleted');
    res.redirect('/assignment');
});
app.post('/assignment/edit/:sno', isLoggedIn, isFaculty, upload.single('content'), (req, res) => {
    const existing = getStatement('SELECT * FROM assignment WHERE sno=?').get(req.params.sno);
    if (!existing) { flash(req, 'error', 'Assignment not found'); return res.redirect('/assignment'); }
    const { branch, semester, course_code, course_name, title, dead_line, remarks, assigned_date } = req.body;
    const content = req.file ? req.file.filename : existing.content;
    if (!branch || !semester || !course_code || !course_name || !title || !dead_line || !assigned_date || !content) { flash(req, 'error', 'All fields required'); return res.redirect('/assignment'); }
    const cleanBranch = branch ? branch.trim().toUpperCase() : null;
    const cleanSemester = semester ? parseInt(semester, 10) : null;
    const assignedCourse = getStatement('SELECT course_name FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?) AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)').get(req.session.user.regnum, course_code, cleanBranch, cleanSemester);
    if (!assignedCourse) { flash(req, 'error', 'Select a course assigned to you for this branch and semester'); return res.redirect('/assignment'); }
    getStatement(`UPDATE assignment SET branch=?, semester=?, course_code=?, course_name=?, title=?, content=?, dead_line=?, remarks=?, assigned_date=? WHERE sno=?`)
        .run(cleanBranch, cleanSemester, course_code, assignedCourse.course_name, title, content, dead_line, remarks, assigned_date, req.params.sno);
    if (req.file && existing.content && existing.content !== content) {
        const oldPath = path.join(uploadsDir, existing.content);
        if (fs.existsSync(oldPath)) fs.unlinkSync(oldPath);
    }
    flash(req, 'success', 'Assignment updated!');
    res.redirect('/assignment');
});
app.post('/assignment/submit/:sno', isLoggedIn, (req, res) => { getStatement(`INSERT OR IGNORE INTO submissions (regnum,item_type,item_sno,submitted_at) VALUES (?,'assignment',?,?)`).run(req.session.user.regnum, req.params.sno, new Date().toISOString()); flash(req, 'success', 'Marked as submitted! ✅'); res.redirect('/assignment'); });
app.post('/assignment/unsubmit/:sno', isLoggedIn, (req, res) => { getStatement("DELETE FROM submissions WHERE regnum=? AND item_type='assignment' AND item_sno=?").run(req.session.user.regnum, req.params.sno); flash(req, 'info', 'Submission undone'); res.redirect('/assignment'); });
app.get('/assignment/submissions/:sno', isLoggedIn, isFaculty, (req, res) => {
    const subs = getStatement(`SELECT s.regnum, u.sname, s.submitted_at FROM submissions s JOIN signup u ON s.regnum=u.regnum WHERE s.item_type='assignment' AND s.item_sno=? ORDER BY s.submitted_at`).all(req.params.sno);
    const item = getStatement('SELECT * FROM assignment WHERE sno=?').get(req.params.sno);
    const total = getStatement("SELECT COUNT(*) as c FROM signup WHERE type='student' AND branch=? AND semester=?").get(item.branch, item.semester).c;
    const comments = getStatement("SELECT * FROM comments WHERE item_type='assignment' AND item_sno=? ORDER BY created_at ASC").all(req.params.sno);
    res.render('submission_list', { user: req.session.user, subs, item, item_type: 'Assignment', total, back: '/assignment', comments });
});

// ─── HOMEWORK ─────────────────────────────────────────────────────────────────
app.get('/home_work', isLoggedIn, (req, res) => {
    const { search, course, status } = req.query;
    const { branch, semester, regnum } = req.session.user;
    const submittedHomework = getSubmittedSet(regnum, 'homework');
    const bookmarkedHomework = getBookmarkSet(regnum, 'homework');
    let q = 'SELECT * FROM home_work WHERE branch=? AND semester=?'; const p = [branch, String(semester)];
    if (search) { q += ' AND (title LIKE ? OR course_name LIKE ? OR course_code LIKE ?)'; p.push(`%${search}%`, `%${search}%`, `%${search}%`); }
    if (course) { q += ' AND course_code=?'; p.push(course); }
    q += ' ORDER BY assigned_date DESC';
    let home_works = getStatement(q).all(...p);
    if (status === 'done') home_works = home_works.filter(h => submittedHomework.has(String(h.sno)));
    else if (status === 'pending') home_works = home_works.filter(h => !submittedHomework.has(String(h.sno)));
    else if (status === 'bookmarked') home_works = home_works.filter(h => bookmarkedHomework.has(String(h.sno)));
    const courses = getStatement('SELECT DISTINCT course_code, course_name FROM home_work WHERE branch=? AND semester=? ORDER BY course_name').all(branch, String(semester));
    const comments = getStatement("SELECT * FROM comments WHERE item_type='homework' ORDER BY created_at ASC").all();
    const daysUntil = (dateStr) => Math.ceil((new Date(dateStr) - new Date()) / 864e5);
    res.render('home_work', { home_works, user: req.session.user, submittedHomework, bookmarkedHomework, courses, courseOptions: req.session.user.type === 'faculty' ? getFacultyCourseOptions(req.session.user.regnum) : [], comments, daysUntil, search: search || '', course: course || '', status: status || '' });
});
app.post('/home_work', isLoggedIn, isFaculty, upload.single('content'), (req, res) => {
    const { branch, semester, course_code, course_name, title, remarks, assigned_date } = req.body;
    const content = req.file ? req.file.filename : null;
    if (!branch || !semester || !course_code || !course_name || !title || !assigned_date || !content) { flash(req, 'error', 'All fields required'); return res.redirect('/home_work'); }
    const cleanBranch = branch ? branch.trim().toUpperCase() : null;
    const cleanSemester = semester ? String(parseInt(semester, 10)) : null;
    const assignedCourse = getStatement('SELECT course_name FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?) AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)').get(req.session.user.regnum, course_code, cleanBranch, cleanSemester);
    if (!assignedCourse) { flash(req, 'error', 'Select a course assigned to you for this branch and semester'); return res.redirect('/home_work'); }
    getStatement(`INSERT INTO home_work (sno,branch,semester,course_code,course_name,title,content,remarks,assigned_date) VALUES (?,?,?,?,?,?,?,?,?)`)
        .run(Date.now().toString(), cleanBranch, cleanSemester, course_code, assignedCourse.course_name, title, content, remarks, assigned_date);
    flash(req, 'success', 'Homework uploaded!');
    res.redirect('/home_work');
});
app.post('/home_work/delete/:sno', isLoggedIn, isFaculty, (req, res) => {
    getStatement('DELETE FROM home_work WHERE sno=?').run(req.params.sno);
    getStatement("DELETE FROM submissions WHERE item_type='homework' AND item_sno=?").run(req.params.sno);
    getStatement("DELETE FROM bookmarks WHERE item_type='homework' AND item_sno=?").run(req.params.sno);
    getStatement("DELETE FROM comments WHERE item_type='homework' AND item_sno=?").run(req.params.sno);
    flash(req, 'success', 'Homework deleted');
    res.redirect('/home_work');
});
app.post('/home_work/edit/:sno', isLoggedIn, isFaculty, upload.single('content'), (req, res) => {
    const existing = getStatement('SELECT * FROM home_work WHERE sno=?').get(req.params.sno);
    if (!existing) { flash(req, 'error', 'Homework not found'); return res.redirect('/home_work'); }
    const { branch, semester, course_code, course_name, title, remarks, assigned_date } = req.body;
    const content = req.file ? req.file.filename : existing.content;
    if (!branch || !semester || !course_code || !course_name || !title || !assigned_date || !content) { flash(req, 'error', 'All fields required'); return res.redirect('/home_work'); }
    const cleanBranch = branch ? branch.trim().toUpperCase() : null;
    const cleanSemester = semester ? String(parseInt(semester, 10)) : null;
    const assignedCourse = getStatement('SELECT course_name FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?) AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)').get(req.session.user.regnum, course_code, cleanBranch, cleanSemester);
    if (!assignedCourse) { flash(req, 'error', 'Select a course assigned to you for this branch and semester'); return res.redirect('/home_work'); }
    getStatement(`UPDATE home_work SET branch=?, semester=?, course_code=?, course_name=?, title=?, content=?, remarks=?, assigned_date=? WHERE sno=?`)
        .run(cleanBranch, cleanSemester, course_code, assignedCourse.course_name, title, content, remarks, assigned_date, req.params.sno);
    if (req.file && existing.content && existing.content !== content) {
        const oldPath = path.join(uploadsDir, existing.content);
        if (fs.existsSync(oldPath)) fs.unlinkSync(oldPath);
    }
    flash(req, 'success', 'Homework updated!');
    res.redirect('/home_work');
});
app.post('/home_work/submit/:sno', isLoggedIn, (req, res) => { getStatement(`INSERT OR IGNORE INTO submissions (regnum,item_type,item_sno,submitted_at) VALUES (?,'homework',?,?)`).run(req.session.user.regnum, req.params.sno, new Date().toISOString()); flash(req, 'success', 'Homework marked done! ✅'); res.redirect('/home_work'); });
app.post('/home_work/unsubmit/:sno', isLoggedIn, (req, res) => { getStatement("DELETE FROM submissions WHERE regnum=? AND item_type='homework' AND item_sno=?").run(req.session.user.regnum, req.params.sno); flash(req, 'info', 'Undone'); res.redirect('/home_work'); });
app.get('/home_work/submissions/:sno', isLoggedIn, isFaculty, (req, res) => {
    const subs = getStatement(`SELECT s.regnum, u.sname, s.submitted_at FROM submissions s JOIN signup u ON s.regnum=u.regnum WHERE s.item_type='homework' AND s.item_sno=? ORDER BY s.submitted_at`).all(req.params.sno);
    const item = getStatement('SELECT * FROM home_work WHERE sno=?').get(req.params.sno);
    const total = getStatement("SELECT COUNT(*) as c FROM signup WHERE type='student' AND branch=? AND semester=?").get(item.branch, item.semester).c;
    const comments = getStatement("SELECT * FROM comments WHERE item_type='homework' AND item_sno=? ORDER BY created_at ASC").all(req.params.sno);
    res.render('submission_list', { user: req.session.user, subs, item, item_type: 'Homework', total, back: '/home_work', comments });
});

// ─── EVENTS ──────────────────────────────────────────────────────────────────
app.get('/event', isLoggedIn, (req, res) => {
    const { type, upcoming } = req.query;
    const today = new Date().toISOString().split('T')[0];
    let q = 'SELECT * FROM event WHERE 1=1'; const p = [];
    if (type) { q += ' AND type=?'; p.push(type); }
    if (upcoming) { q += ' AND event_date >= ?'; p.push(today); }
    q += ' ORDER BY event_date DESC';
    const events = getStatement(q).all(...p);
    // For calendar view: get all future events
    const calEvents = getStatement("SELECT * FROM event WHERE event_date >= ? ORDER BY event_date ASC").all(today);
    const daysUntil = (dateStr) => Math.ceil((new Date(dateStr) - new Date()) / 864e5);
    res.render('event', { user: req.session.user, events, calEvents, daysUntil, today, type: type || '', upcoming: upcoming || '' });
});
app.post('/event', isLoggedIn, isFaculty, upload.single('circular_image'), (req, res) => {
    const { event_name, event_date, duration, type, staff_coardinator } = req.body;
    const img = req.file ? req.file.filename : null;
    if (!event_name || !event_date || !duration || !type || !staff_coardinator || !img) { flash(req, 'error', 'All fields required'); return res.redirect('/event'); }
    getStatement(`INSERT INTO event (sno,event_name,event_date,duration,type,staff_coardinator,circular_image) VALUES (?,?,?,?,?,?,?)`)
        .run(Date.now().toString(), event_name, event_date, duration, type, staff_coardinator, img);
    flash(req, 'success', 'Event added!');
    res.redirect('/event');
});
app.post('/event/delete/:sno', isLoggedIn, isFaculty, (req, res) => {
    getStatement('DELETE FROM event WHERE sno=?').run(req.params.sno);
    flash(req, 'success', 'Event deleted');
    res.redirect('/event');
});

// ─── MISC ─────────────────────────────────────────────────────────────────────
app.get('/time_table', isLoggedIn, (req, res) => {
    const today = new Date().getDay(); // 0=Sunday, 1=Monday, ..., 6=Saturday
    const days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
    const periods = ['08:00 - 09:00', '09:00 - 10:00', '10:00 - 11:00', '11:00 - 12:00', '12:00 - 01:00', '01:00 - 02:00', '02:00 - 03:00'];
    const slotColors = ['bg-blue-100 text-blue-700', 'bg-green-100 text-green-700', 'bg-purple-100 text-purple-700', 'bg-yellow-100 text-yellow-700', 'bg-red-100 text-red-700', 'bg-indigo-100 text-indigo-700', 'bg-pink-100 text-pink-700'];
    const { branch, semester, regnum, type } = req.session.user;

    const facultyScopes = type === 'faculty' ? getStatement(`
        SELECT DISTINCT branch, CAST(semester AS INTEGER) AS semester
        FROM attendance_courses
        WHERE UPPER(faculty_regnum)=UPPER(?)
        ORDER BY branch, semester
    `).all(regnum) : [];
    const availableBranches = [...new Set(facultyScopes.map(scope => normalizeText(scope.branch).toUpperCase()))];
    const requestedBranch = normalizeText(req.query.branch).toUpperCase();
    const requestedSemester = parseInt(req.query.semester, 10);
    const defaultBranch = availableBranches.includes(normalizeText(branch).toUpperCase()) ? normalizeText(branch).toUpperCase() : (availableBranches[0] || normalizeText(branch).toUpperCase());
    const selectedBranch = type === 'faculty' ? (availableBranches.includes(requestedBranch) ? requestedBranch : defaultBranch) : normalizeText(branch).toUpperCase();
    const semesterOptions = facultyScopes.filter(scope => normalizeText(scope.branch).toUpperCase() === selectedBranch);
    const availableSemesters = [...new Set(semesterOptions.map(scope => Number(scope.semester)))].sort((a, b) => a - b);
    const defaultSemester = availableSemesters.includes(Number(semester)) ? Number(semester) : (availableSemesters[0] || Number(semester));
    const selectedSemester = type === 'faculty' && availableSemesters.includes(requestedSemester) ? requestedSemester : defaultSemester;

    const entries = type === 'faculty'
        ? getStatement(`
            SELECT * FROM timetable_entries
            WHERE UPPER(branch)=UPPER(?)
              AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)
            ORDER BY day, period
        `).all(selectedBranch, String(selectedSemester))
        : getStatement(`
            SELECT * FROM timetable_entries
            WHERE UPPER(branch)=UPPER(?)
              AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)
              AND (section='all' OR section='')
            ORDER BY day,period
        `).all(branch, String(semester));

    res.render('time_table', {
        user: req.session.user,
        today,
        days,
        periods,
        slotColors,
        entries,
        branchOptions: availableBranches,
        semesterOptions: availableSemesters,
        selectedBranch,
        selectedSemester
    });
});
app.get('/syllabus', isLoggedIn, (req, res) => {
    const { branch, semester } = req.session.user;
    const selectedSemester = parseInt(req.query.semester || semester, 10);
    const syllabus = getStatement(`
        SELECT * FROM syllabus_entries
        WHERE UPPER(branch)=UPPER(?) AND semester=?
        ORDER BY course_code
    `).all(branch, selectedSemester);
    const semesters = getStatement('SELECT DISTINCT semester FROM syllabus_entries WHERE UPPER(branch)=UPPER(?) ORDER BY semester').all(branch);
    const documentSemesters = getStatement('SELECT DISTINCT semester FROM syllabus_documents WHERE UPPER(branch)=UPPER(?) ORDER BY semester').all(branch);
    const syllabusDocuments = getStatement(`
        SELECT * FROM syllabus_documents
        WHERE UPPER(branch)=UPPER(?) AND semester=?
        ORDER BY created_at DESC
    `).all(branch, selectedSemester);
    const availableSemesters = [...new Set([...semesters, ...documentSemesters].map(item => Number(item.semester)))].sort((a, b) => a - b);
    const courseOptions = req.session.user.type === 'faculty' ? getFacultyCourseOptions(req.session.user.regnum) : [];
    res.render('syllabus', { user: req.session.user, syllabus, syllabusDocuments, semesters: availableSemesters, selectedSemester, courseOptions });
});
app.post('/syllabus/upload', isLoggedIn, isFaculty, (req, res, next) => syllabusUpload.single('syllabus_file')(req, res, (error) => {
    if (error) { flash(req, 'error', error.message); return res.redirect('/syllabus'); }
    next();
}), (req, res) => {
    const semester = parseInt(req.body.semester, 10);
    const courseCode = normalizeText(req.body.course_code).toUpperCase();
    const branch = normalizeText(req.session.user.branch).toUpperCase();
    if (!req.file || !Number.isInteger(semester) || semester < 1 || semester > 10 || !courseCode) {
        if (req.file) fs.unlinkSync(req.file.path);
        flash(req, 'error', 'Choose a file, semester, and subject');
        return res.redirect('/syllabus');
    }
    const assignedCourse = getStatement(`
        SELECT course_code, course_name FROM attendance_courses
        WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?)
          AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=?
    `).get(req.session.user.regnum, courseCode, branch, semester);
    if (!assignedCourse) {
        if (req.file) fs.unlinkSync(req.file.path);
        flash(req, 'error', 'Choose a file, semester, and a subject assigned to you');
        return res.redirect('/syllabus');
    }
    getStatement(`
        INSERT INTO syllabus_documents (branch,semester,course_code,course_name,filename,original_name,mime_type,created_by,created_at)
        VALUES (?,?,?,?,?,?,?,?,?)
    `).run(branch, semester, assignedCourse.course_code, assignedCourse.course_name, req.file.filename, req.file.originalname, req.file.mimetype, req.session.user.regnum, new Date().toISOString());
    flash(req, 'success', `Syllabus file uploaded for ${assignedCourse.course_name}`);
    res.redirect(`/syllabus?semester=${semester}`);
});
app.post('/syllabus/delete/:id', isLoggedIn, isFaculty, (req, res) => {
    const document = getStatement('SELECT * FROM syllabus_documents WHERE id=? AND created_by=?').get(req.params.id, req.session.user.regnum);
    if (!document) { flash(req, 'error', 'Syllabus file not found'); return res.redirect('/syllabus'); }
    getStatement('DELETE FROM syllabus_documents WHERE id=? AND created_by=?').run(req.params.id, req.session.user.regnum);
    const filePath = path.join(uploadsDir, document.filename);
    if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
    flash(req, 'success', 'Syllabus file deleted');
    res.redirect(`/syllabus?semester=${document.semester}`);
});
app.post('/time_table/save', isLoggedIn, isFaculty, (req, res) => {
    const { branch, semester, section, day, period, start_time, end_time, subject, subject_code, faculty, room } = req.body;
    const parsedSemester = parseInt(semester, 10);
    const parsedPeriod = parsePeriod(period);
    const cleanDay = normalizeDay(day);
    if (!branch?.trim() || !Number.isInteger(parsedSemester) || parsedSemester < 1 || parsedSemester > 10 || !parsedPeriod || !cleanDay || !subject?.trim()) {
        flash(req, 'error', 'Branch, semester, day, period, and subject are required');
        return res.redirect('/time_table');
    }
    const cleanBranch = branch.trim().toUpperCase();
    const facultyScopes = getStatement(`
        SELECT DISTINCT branch, CAST(semester AS INTEGER) AS semester
        FROM attendance_courses
        WHERE UPPER(faculty_regnum)=UPPER(?)
    `).all(req.session.user.regnum);
    const allowedScope = facultyScopes.some(scope => normalizeText(scope.branch).toUpperCase() === cleanBranch && Number(scope.semester) === Number(parsedSemester));
    if (!allowedScope) {
        flash(req, 'error', 'You can only edit timetable entries for your assigned branch and semester');
        return res.redirect('/time_table');
    }
    const cleanSection = section?.trim().toUpperCase() || 'all';
    const conflict = getStatement(`
        SELECT faculty, room FROM timetable_entries
        WHERE day=? AND period=? AND branch=? AND semester=? AND section=? AND created_by<>?
          AND ((faculty<>'' AND UPPER(faculty)=UPPER(?)) OR (room<>'' AND UPPER(room)=UPPER(?)))
    `).get(cleanDay, parsedPeriod, cleanBranch, parsedSemester, cleanSection, req.session.user.regnum, faculty?.trim() || '', room?.trim() || '');
    if (conflict) {
        flash(req, 'error', 'Timetable conflict: the faculty member or room is already assigned at this time');
        return res.redirect(`/time_table?branch=${encodeURIComponent(cleanBranch)}&semester=${encodeURIComponent(parsedSemester)}`);
    }
    getStatement(`
        INSERT INTO timetable_entries
          (branch,semester,section,day,period,start_time,end_time,subject,subject_code,faculty,room,created_by,updated_at)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(branch,semester,section,day,period) DO UPDATE SET
          start_time=excluded.start_time, end_time=excluded.end_time, subject=excluded.subject,
          subject_code=excluded.subject_code, faculty=excluded.faculty, room=excluded.room,
          created_by=excluded.created_by, updated_at=excluded.updated_at
    `).run(cleanBranch, parsedSemester, cleanSection, cleanDay, parsedPeriod, start_time?.trim() || '', end_time?.trim() || '', subject.trim(), subject_code?.trim().toUpperCase() || '', faculty?.trim() || '', room?.trim() || '', req.session.user.regnum, new Date().toISOString());
    flash(req, 'success', 'Timetable updated');
    res.redirect(`/time_table?branch=${encodeURIComponent(cleanBranch)}&semester=${encodeURIComponent(parsedSemester)}`);
});
app.post('/time_table/delete/:id', isLoggedIn, isFaculty, (req, res) => {
    getStatement('DELETE FROM timetable_entries WHERE id=? AND created_by=?').run(req.params.id, req.session.user.regnum);
    flash(req, 'success', 'Timetable entry removed');
    res.redirect('/time_table');
});
app.post('/time_table/import', isLoggedIn, isFaculty, timetableUploadMiddleware, (req, res) => {
    if (!req.file) { flash(req, 'error', 'Choose an Excel or CSV timetable file'); return res.redirect('/time_table'); }
    const selectedBranch = normalizeText(req.body.branch).toUpperCase();
    const selectedSemester = parseInt(req.body.semester, 10);
    const facultyScopes = getStatement(`
        SELECT DISTINCT branch, CAST(semester AS INTEGER) AS semester
        FROM attendance_courses
        WHERE UPPER(faculty_regnum)=UPPER(?)
    `).all(req.session.user.regnum);
    const allowedScope = facultyScopes.some(scope => normalizeText(scope.branch).toUpperCase() === selectedBranch && Number(scope.semester) === Number(selectedSemester));
    if (!selectedBranch || !Number.isInteger(selectedSemester) || !allowedScope) {
        flash(req, 'error', 'Choose a valid branch and semester before importing the timetable');
        return res.redirect('/time_table');
    }
    try {
        const rows = timetableRowsFromWorkbook(req.file.buffer);
        const invalidScope = rows.find(row => row.branch !== selectedBranch || Number(row.semester) !== Number(selectedSemester));
        if (invalidScope) {
            flash(req, 'error', `Row ${invalidScope.rowNumber} uses ${invalidScope.branch} / Sem ${invalidScope.semester}, but the selected upload scope is ${selectedBranch} / Sem ${selectedSemester}.`);
            return res.redirect(`/time_table?branch=${encodeURIComponent(selectedBranch)}&semester=${encodeURIComponent(selectedSemester)}`);
        }
        const conflict = timetableConflict(rows);
        if (conflict) { flash(req, 'error', conflict); return res.redirect(`/time_table?branch=${encodeURIComponent(selectedBranch)}&semester=${encodeURIComponent(selectedSemester)}`); }
        const saveRows = db.transaction(() => {
            const save = getStatement(`
                INSERT INTO timetable_entries
                  (branch,semester,section,day,period,start_time,end_time,subject,subject_code,faculty,room,created_by,updated_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)
                ON CONFLICT(branch,semester,section,day,period) DO UPDATE SET
                  start_time=excluded.start_time, end_time=excluded.end_time, subject=excluded.subject,
                  subject_code=excluded.subject_code, faculty=excluded.faculty, room=excluded.room,
                  created_by=excluded.created_by, updated_at=excluded.updated_at
            `);
            rows.forEach(row => save.run(row.branch, row.semester, row.section, row.day, row.period, row.start_time, row.end_time, row.subject, row.subject_code, row.faculty, row.room, req.session.user.regnum, new Date().toISOString()));
        });
        saveRows();
        flash(req, 'success', `Imported ${rows.length} timetable rows for ${selectedBranch} / Sem ${selectedSemester}`);
        return res.redirect(`/time_table?branch=${encodeURIComponent(selectedBranch)}&semester=${encodeURIComponent(selectedSemester)}`);
    } catch (error) {
        flash(req, 'error', error.message);
        return res.redirect(`/time_table?branch=${encodeURIComponent(selectedBranch)}&semester=${encodeURIComponent(selectedSemester)}`);
    }
});
app.get('/contact', isLoggedIn, (req, res) => res.render('contact', { user: req.session.user }));

// ─── ATTENDANCE ───────────────────────────────────────────────────────────────
app.get('/attendance', isLoggedIn, (req, res) => {
    const { regnum, branch, semester, type } = req.session.user;
    if (type === 'faculty') {
        const facultyScopes = getStatement(`
            SELECT DISTINCT UPPER(branch) AS branch, CAST(semester AS INTEGER) AS semester
            FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?)
            ORDER BY branch, semester
        `).all(regnum);
        const availableBranches = [...new Set(facultyScopes.map(scope => scope.branch))];
        const requestedBranch = normalizeText(req.query.branch).toUpperCase();
        const selectedBranch = availableBranches.includes(requestedBranch) ? requestedBranch : (availableBranches[0] || normalizeText(branch).toUpperCase());
        const availableSemesters = [...new Set(facultyScopes.filter(scope => scope.branch === selectedBranch).map(scope => Number(scope.semester)))].sort((a, b) => a - b);
        const requestedSemester = parseInt(req.query.semester, 10);
        const selectedSemester = availableSemesters.includes(requestedSemester) ? requestedSemester : (availableSemesters[0] || Number(semester));
        const courses = getStatement(`
            SELECT ac.*, COUNT(DISTINCT al.class_date||al.period) as class_count
            FROM attendance_courses ac
            LEFT JOIN attendance_log al ON UPPER(al.course_code)=UPPER(ac.course_code) AND al.faculty_regnum=ac.faculty_regnum
            WHERE UPPER(ac.faculty_regnum)=UPPER(?) AND UPPER(ac.branch)=UPPER(?) AND CAST(ac.semester AS INTEGER)=CAST(? AS INTEGER)
            GROUP BY ac.id ORDER BY ac.course_name
        `).all(regnum, selectedBranch, selectedSemester);
                const students = getStatement(`
                        SELECT regnum,sname,branch,semester
                        FROM signup
                        WHERE type='student'
                            AND EXISTS (
                                    SELECT 1 FROM attendance_courses ac
                                    WHERE UPPER(ac.faculty_regnum)=UPPER(?)
                                        AND UPPER(ac.branch)=UPPER(?)
                                        AND CAST(ac.semester AS INTEGER)=CAST(? AS INTEGER)
                                        AND UPPER(ac.branch)=UPPER(signup.branch)
                                        AND CAST(ac.semester AS INTEGER)=CAST(signup.semester AS INTEGER)
                            )
                        ORDER BY sname
                                `).all(regnum, selectedBranch, selectedSemester);
        const recentLog = getStatement(`
                        SELECT course_code, class_date, period,
              SUM(CASE WHEN status='present' THEN 1 ELSE 0 END) as present_count,
              SUM(CASE WHEN status='absent'  THEN 1 ELSE 0 END) as absent_count
                        FROM attendance_log WHERE UPPER(faculty_regnum)=UPPER(?)
                            AND UPPER(course_code) IN (SELECT UPPER(course_code) FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=CAST(? AS INTEGER))
            GROUP BY course_code,class_date,period ORDER BY class_date DESC, period DESC LIMIT 10
                `).all(regnum, regnum, selectedBranch, selectedSemester);
                res.render('attendance', { user: req.session.user, courses, courseOptions: courses, students, recentLog, rows: [], availableBranches, availableSemesters, selectedBranch, selectedSemester });
    } else {
        // Student sees their own attendance per course
        const rows = getStatement(`
            SELECT
                ac.course_code, ac.course_name,
                s.sname as faculty_name,
                COUNT(DISTINCT al.class_date || ':' || al.period) as total_classes,
                COALESCE(SUM(CASE WHEN UPPER(al.student_regnum)=UPPER(?) AND al.status='present' THEN 1 ELSE 0 END), 0) as attended
            FROM attendance_courses ac
            JOIN signup s ON UPPER(s.regnum)=UPPER(ac.faculty_regnum)
            LEFT JOIN attendance_log al
              ON UPPER(al.course_code)=UPPER(ac.course_code)
             AND UPPER(al.faculty_regnum)=UPPER(ac.faculty_regnum)
            WHERE UPPER(ac.branch)=UPPER(?)
              AND CAST(ac.semester AS INTEGER)=CAST(? AS INTEGER)
            GROUP BY ac.course_code, ac.course_name, s.sname
            ORDER BY ac.course_name
        `).all(regnum, String(branch), String(semester));
        res.render('attendance', { user: req.session.user, rows, courses: [], students: [], recentLog: [] });
    }
});

// Faculty: setup a course
app.post('/attendance/setup', isLoggedIn, isFaculty, (req, res) => {
    const { course_code, course_name, branch, semester } = req.body;
    const { regnum } = req.session.user;
    const cleanBranch = (branch || req.session.user.branch).trim().toUpperCase();
    const parsedSemester = parseInt(semester || req.session.user.semester, 10);
    if (!course_code?.trim() || !course_name?.trim() || !Number.isInteger(parsedSemester) || parsedSemester < 1 || parsedSemester > 10) {
        flash(req, 'error', 'Course code, course name, and a valid semester are required');
        return res.redirect('/attendance');
    }
    const cleanSemester = String(parsedSemester);
    getStatement(`INSERT INTO attendance_courses (faculty_regnum,course_code,course_name,branch,semester,created_at)
        VALUES (?,?,?,?,?,?)
        ON CONFLICT(faculty_regnum,course_code) DO UPDATE SET course_name=excluded.course_name, branch=excluded.branch, semester=excluded.semester`)
        .run(regnum, course_code.trim().toUpperCase(), course_name.trim(), cleanBranch, cleanSemester, new Date().toISOString());
    flash(req, 'success', 'Course saved!');
    res.redirect('/attendance');
});

// Faculty: mark attendance for a class session
app.post('/attendance/mark', isLoggedIn, isFaculty, (req, res) => {
    const { course_code, class_date, period } = req.body;
    const rawPresent = req.body['present[]'] ?? req.body.present ?? [];
    const present_list = Array.isArray(rawPresent) ? rawPresent : Array.isArray(rawPresent?.split) ? rawPresent.split(',') : [rawPresent];
    const { regnum, branch, semester } = req.session.user;
    const now = new Date().toISOString();
        const course = getStatement('SELECT * FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?)').get(regnum, course_code);
    if (!course) { flash(req, 'error', 'Course not found'); return res.redirect('/attendance'); }
        const allStudents = getStatement(`
                SELECT regnum FROM signup
                WHERE type='student'
                    AND UPPER(branch)=UPPER(?)
                    AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)
        `).all(course.branch, String(course.semester));
    const presentSet = new Set((present_list || []).filter(Boolean).map(v => normalizeRegnum(v)));
    const stmt = getStatement(`INSERT INTO attendance_log (faculty_regnum,course_code,student_regnum,class_date,period,status,created_at)
        VALUES (?,?,?,?,?,?,?)
        ON CONFLICT(faculty_regnum,course_code,student_regnum,class_date,period) DO UPDATE SET status=excluded.status`);
    allStudents.forEach(s => {
        const studentReg = normalizeRegnum(s.regnum);
        stmt.run(normalizeRegnum(regnum), normalizeRegnum(course_code), studentReg, class_date, parseInt(period) || 1, presentSet.has(studentReg) ? 'present' : 'absent', now);
    });
    flash(req, 'success', `Attendance marked for ${allStudents.length} students!`);
    res.redirect('/attendance');
});

// Faculty: view per-course student attendance
app.get('/attendance/course/:code', isLoggedIn, isFaculty, (req, res) => {
    const { regnum } = req.session.user;
    const code = req.params.code;
    const course = getStatement('SELECT * FROM attendance_courses WHERE faculty_regnum=? AND course_code=?').get(regnum, code);
    if (!course) return res.redirect('/attendance');
    const totalClasses = getStatement(`SELECT COUNT(DISTINCT class_date||period) as c FROM attendance_log WHERE faculty_regnum=? AND UPPER(course_code)=UPPER(?)`).get(regnum, code).c;
    const students = getStatement(`
        SELECT s.regnum, s.sname,
          SUM(CASE WHEN al.status='present' THEN 1 ELSE 0 END) as attended
        FROM signup s
        LEFT JOIN attendance_log al ON UPPER(al.student_regnum)=UPPER(s.regnum) AND UPPER(al.course_code)=UPPER(?) AND al.faculty_regnum=?
                WHERE s.type='student'
                    AND UPPER(s.branch)=UPPER(?)
                    AND CAST(s.semester AS INTEGER)=CAST(? AS INTEGER)
        GROUP BY s.regnum ORDER BY s.sname
    `).all(code, regnum, String(course.branch), String(course.semester));
    res.render('attendance_course', { user: req.session.user, course, students, totalClasses });
});

// Faculty: delete course
app.post('/attendance/course/delete/:id', isLoggedIn, isFaculty, (req, res) => {
    const row = getStatement('SELECT * FROM attendance_courses WHERE id=? AND faculty_regnum=?').get(req.params.id, req.session.user.regnum);
    if (row) {
        getStatement('DELETE FROM attendance_log WHERE faculty_regnum=? AND course_code=?').run(row.faculty_regnum, row.course_code);
        getStatement('DELETE FROM attendance_courses WHERE id=?').run(req.params.id);
    }
    flash(req, 'success', 'Course deleted.');
    res.redirect('/attendance');
});

// ─── INTERNAL MARKS ───────────────────────────────────────────────────────────
app.get('/marks', isLoggedIn, (req, res) => {
    const { regnum, branch, semester } = req.session.user;
    if (req.session.user.type === 'faculty') {
        const facultyCourseScopes = getStatement(`
            SELECT DISTINCT UPPER(branch) AS branch, CAST(semester AS INTEGER) AS semester
            FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?)
            ORDER BY branch, semester
        `).all(regnum);
        const availableBranches = [...new Set(facultyCourseScopes.map(scope => scope.branch))];
        const requestedBranch = normalizeText(req.query.branch).toUpperCase();
        const selectedBranch = availableBranches.includes(requestedBranch) ? requestedBranch : (availableBranches[0] || normalizeText(branch).toUpperCase());
        const availableSemesters = [...new Set(facultyCourseScopes.filter(scope => scope.branch === selectedBranch).map(scope => Number(scope.semester)))].sort((a, b) => a - b);
        const requestedSemester = parseInt(req.query.semester, 10);
        const selectedSemester = availableSemesters.includes(requestedSemester) ? requestedSemester : (availableSemesters[0] || Number(semester));
        const requestedCourse = normalizeText(req.query.course).toUpperCase();
        const search = normalizeText(req.query.search);
                const scopedFacultyCourses = getStatement(`
            SELECT * FROM attendance_courses
            WHERE UPPER(faculty_regnum)=UPPER(?)
              AND UPPER(branch)=UPPER(?)
              AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)
            ORDER BY course_name
                `).all(regnum, selectedBranch, selectedSemester);
                const selectedCourse = scopedFacultyCourses.some(course => course.course_code.toUpperCase() === requestedCourse) ? requestedCourse : '';
                const facultyCourses = selectedCourse
                        ? scopedFacultyCourses.filter(course => course.course_code.toUpperCase() === selectedCourse)
                        : scopedFacultyCourses;
        const facultyMarkRows = getStatement(`
            SELECT s.regnum, s.sname, s.branch, s.semester,
                   ac.course_code, ac.course_name, im.id,
                   COALESCE(im.test1, 0) AS test1,
                   COALESCE(im.test2, 0) AS test2,
                   COALESCE(im.test3, 0) AS test3,
                   COALESCE(im.max_marks, 50) AS max_marks,
                   im.updated_at
            FROM attendance_courses ac
            JOIN signup s
              ON s.type='student'
             AND UPPER(s.branch)=UPPER(ac.branch)
             AND CAST(s.semester AS INTEGER)=CAST(ac.semester AS INTEGER)
            LEFT JOIN internal_marks im
              ON UPPER(im.regnum)=UPPER(s.regnum)
             AND UPPER(im.course_code)=UPPER(ac.course_code)
                        WHERE UPPER(ac.faculty_regnum)=UPPER(?)
                            AND UPPER(ac.branch)=UPPER(?)
                            AND CAST(ac.semester AS INTEGER)=CAST(? AS INTEGER)
                              AND (?='' OR UPPER(ac.course_code)=UPPER(?))
                            AND (?='' OR s.sname LIKE ? OR s.regnum LIKE ?)
            ORDER BY ac.course_name, s.sname
                `).all(regnum, selectedBranch, selectedSemester, selectedCourse, selectedCourse, search, `%${search}%`, `%${search}%`);
                return res.render('faculty_marks', { user: req.session.user, facultyCourses, facultyMarkRows, availableBranches, availableSemesters, selectedBranch, selectedSemester, selectedCourse, search });
    }

    const rows = getStatement(`
        SELECT ac.course_code, ac.course_name, ac.branch, ac.semester,
               im.id, COALESCE(im.test1, 0) AS test1,
               COALESCE(im.test2, 0) AS test2,
               COALESCE(im.test3, 0) AS test3,
               COALESCE(im.max_marks, 50) AS max_marks,
               im.updated_at
        FROM attendance_courses ac
        LEFT JOIN internal_marks im
          ON UPPER(im.regnum)=UPPER(?)
         AND UPPER(im.course_code)=UPPER(ac.course_code)
        WHERE UPPER(ac.branch)=UPPER(?)
          AND CAST(ac.semester AS INTEGER)=CAST(? AS INTEGER)
        GROUP BY ac.course_code, ac.course_name, ac.branch, ac.semester, im.id
        ORDER BY ac.course_name
    `).all(regnum, branch, String(semester));
    res.render('marks', { user: req.session.user, rows, facultyCourses: [], facultyMarkRows: [] });
});
app.post('/marks/save', isLoggedIn, (req, res) => {
    if (req.session.user.type === 'faculty') {
        flash(req, 'error', 'Faculty can view student marks but cannot enter marks from the student form');
        return res.redirect('/marks');
    }
    const { courses } = req.body;
    const { regnum, branch, semester } = req.session.user;
    const now = new Date().toISOString();
    const entries = Array.isArray(courses) ? courses : [courses];
    entries.forEach(c => {
        if (!c || !c.course_code) return;
                const course = getStatement(`
                        SELECT course_name FROM attendance_courses
                        WHERE UPPER(course_code)=UPPER(?)
                            AND UPPER(branch)=UPPER(?)
                            AND CAST(semester AS TEXT)=CAST(? AS TEXT)
                        LIMIT 1
                `).get(c.course_code, branch, String(semester));
                if (!course) return;
        getStatement(`INSERT INTO internal_marks (regnum,branch,semester,course_code,course_name,test1,test2,test3,max_marks,updated_at)
            VALUES (?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(regnum,course_code) DO UPDATE SET
            course_name=excluded.course_name, test1=excluded.test1, test2=excluded.test2,
            test3=excluded.test3, max_marks=excluded.max_marks, updated_at=excluded.updated_at`)
            .run(regnum, branch, String(semester), c.course_code, course.course_name,
                parseFloat(c.test1) || 0, parseFloat(c.test2) || 0, parseFloat(c.test3) || 0,
                parseFloat(c.max_marks) || 50, now);
    });
    flash(req, 'success', 'Marks saved!');
    res.redirect('/marks');
});
app.post('/marks/delete/:id', isLoggedIn, (req, res) => {
    if (req.session.user.type === 'faculty') return res.status(403).send('Faculty cannot delete student marks');
    getStatement('DELETE FROM internal_marks WHERE id=? AND regnum=?').run(req.params.id, req.session.user.regnum);
    res.redirect('/marks');
});

// ─── CGPA ─────────────────────────────────────────────────────────────────────
app.get('/cgpa', isLoggedIn, (req, res) => {
    if (req.session.user.type === 'faculty') {
        const facultyEntries = getStatement(`
            SELECT DISTINCT s.regnum, s.sname, s.branch, s.semester,
                   c.semester_label, c.gpa, c.credits
            FROM attendance_courses ac
            JOIN signup s
              ON s.type='student'
             AND UPPER(s.branch)=UPPER(ac.branch)
             AND CAST(s.semester AS INTEGER)=CAST(ac.semester AS INTEGER)
            JOIN cgpa_entries c ON UPPER(c.regnum)=UPPER(s.regnum)
            WHERE UPPER(ac.faculty_regnum)=UPPER(?)
            ORDER BY s.branch, s.semester, s.sname, c.id
        `).all(req.session.user.regnum);
        return res.render('cgpa', { user: req.session.user, entries: [], facultyEntries });
    }
    const entries = getStatement('SELECT * FROM cgpa_entries WHERE regnum=? ORDER BY id').all(req.session.user.regnum);
    res.render('cgpa', { user: req.session.user, entries, facultyEntries: [] });
});
app.post('/cgpa/save', isLoggedIn, (req, res) => {
    const { semester_label, gpa, credits } = req.body;
    if (!semester_label || !gpa) { flash(req, 'error', 'Semester and GPA required'); return res.redirect('/cgpa'); }
    getStatement(`INSERT INTO cgpa_entries (regnum,semester_label,gpa,credits) VALUES (?,?,?,?)
        ON CONFLICT(regnum,semester_label) DO UPDATE SET gpa=excluded.gpa, credits=excluded.credits`)
        .run(req.session.user.regnum, semester_label, parseFloat(gpa), parseInt(credits) || 20);
    flash(req, 'success', 'Semester added!');
    res.redirect('/cgpa');
});
app.post('/cgpa/delete/:id', isLoggedIn, (req, res) => {
    getStatement('DELETE FROM cgpa_entries WHERE id=? AND regnum=?').run(req.params.id, req.session.user.regnum);
    res.redirect('/cgpa');
});

// ─── EXAMS ────────────────────────────────────────────────────────────────────
app.get('/exams', isLoggedIn, (req, res) => {
    const { branch, semester } = req.session.user;
    const today = new Date().toISOString().split('T')[0];
    const exams = getStatement(`SELECT * FROM exams WHERE (branch=? OR branch='all') AND (semester=? OR semester='all') ORDER BY exam_date ASC`).all(branch, String(semester));
    res.render('exams', { user: req.session.user, exams, today, courseOptions: req.session.user.type === 'faculty' ? getFacultyCourseOptions(req.session.user.regnum) : [] });
});
app.post('/exams', isLoggedIn, isFaculty, (req, res) => {
    const { branch, semester, course_code, course_name, exam_type, exam_date, start_time, end_time, hall, max_marks, remarks } = req.body;
    const cleanBranch = branch && branch !== 'all' ? branch.trim().toUpperCase() : 'all';
    const cleanSemester = semester && semester !== 'all' ? String(parseInt(semester, 10)) : 'all';
    const assignedCourse = getStatement('SELECT course_name FROM attendance_courses WHERE UPPER(faculty_regnum)=UPPER(?) AND UPPER(course_code)=UPPER(?) AND UPPER(branch)=UPPER(?) AND CAST(semester AS INTEGER)=CAST(? AS INTEGER)').get(req.session.user.regnum, course_code, cleanBranch, cleanSemester);
    if (!assignedCourse) { flash(req, 'error', 'Select a course assigned to you for this branch and semester'); return res.redirect('/exams'); }
    getStatement(`INSERT INTO exams (branch,semester,course_code,course_name,exam_type,exam_date,start_time,end_time,hall,max_marks,remarks,created_by,created_at)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)`)
        .run(cleanBranch, cleanSemester, course_code, assignedCourse.course_name, exam_type, exam_date, start_time, end_time, hall, parseFloat(max_marks) || 100, remarks, req.session.user.regnum, new Date().toISOString());
    flash(req, 'success', 'Exam scheduled!');
    res.redirect('/exams');
});
app.post('/exams/delete/:id', isLoggedIn, isFaculty, (req, res) => {
    getStatement('DELETE FROM exams WHERE id=?').run(req.params.id);
    flash(req, 'success', 'Exam deleted');
    res.redirect('/exams');
});

// ─── STUDENT FILE SUBMISSION (upload file for assignment/homework) ─────────────
app.post('/submit-file/:type/:sno', isLoggedIn, upload.single('submission_file'), (req, res) => {
    if (!req.file) { flash(req, 'error', 'Please select a file'); return res.redirect(req.headers.referer || '/assignment'); }
    const { type, sno } = req.params;
    const { remarks } = req.body;
    getStatement(`INSERT INTO student_file_submissions (regnum,item_type,item_sno,filename,original_name,submitted_at,remarks)
        VALUES (?,?,?,?,?,?,?)`)
        .run(req.session.user.regnum, type, sno, req.file.filename, req.file.originalname, new Date().toISOString(), remarks || '');
    // Also mark as submitted in submissions table
    getStatement(`INSERT OR IGNORE INTO submissions (regnum,item_type,item_sno,submitted_at) VALUES (?,?,?,?)`)
        .run(req.session.user.regnum, type, sno, new Date().toISOString());
    flash(req, 'success', `File submitted successfully! ✅`);
    const back = type === 'assignment' ? '/assignment' : '/home_work';
    res.redirect(back);
});
app.get('/my-submissions', isLoggedIn, (req, res) => {
    const { regnum } = req.session.user;
    const files = getStatement('SELECT * FROM student_file_submissions WHERE regnum=? ORDER BY submitted_at DESC').all(regnum);
    res.render('my_submissions', { user: req.session.user, files });
});
// Faculty: view all file submissions for an item
app.get('/file-submissions/:type/:sno', isLoggedIn, isFaculty, (req, res) => {
    const { type, sno } = req.params;
    const files = getStatement(`SELECT f.*, u.sname FROM student_file_submissions f JOIN signup u ON f.regnum=u.regnum WHERE f.item_type=? AND f.item_sno=? ORDER BY f.submitted_at DESC`).all(type, sno);
    res.render('file_submissions', { user: req.session.user, files, type, sno });
});

// ─── REPORT (printable) ──────────────────────────────────────────────────────
app.get('/report', isLoggedIn, (req, res) => {
    const { regnum, branch, semester } = req.session.user;
    const profile = getStatement('SELECT * FROM signup WHERE regnum=?').get(regnum);
        const attend = getStatement(`
                SELECT ac.course_code, ac.course_name,
                             COUNT(DISTINCT al.class_date || ':' || al.period) AS total_classes,
                             COALESCE(SUM(CASE WHEN al.student_regnum=? AND al.status='present' THEN 1 ELSE 0 END), 0) AS attended
                FROM attendance_courses ac
                LEFT JOIN attendance_log al
                    ON UPPER(al.course_code)=UPPER(ac.course_code)
                 AND UPPER(al.faculty_regnum)=UPPER(ac.faculty_regnum)
                WHERE UPPER(ac.branch)=UPPER(?)
                    AND CAST(ac.semester AS INTEGER)=CAST(? AS INTEGER)
                GROUP BY ac.course_code, ac.course_name
                ORDER BY ac.course_name
        `).all(regnum, branch, String(semester));
    const marks = getStatement('SELECT * FROM internal_marks WHERE regnum=? ORDER BY course_name').all(regnum);
    const cgpa = getStatement('SELECT * FROM cgpa_entries WHERE regnum=? ORDER BY id').all(regnum);
    const subA = getStatement("SELECT COUNT(*) as c FROM submissions WHERE regnum=? AND item_type='assignment'").get(regnum).c;
    const subHW = getStatement("SELECT COUNT(*) as c FROM submissions WHERE regnum=? AND item_type='homework'").get(regnum).c;
    const tA = getStatement('SELECT COUNT(*) as c FROM assignment WHERE branch=? AND semester=?').get(branch, semester).c;
    const tHW = getStatement('SELECT COUNT(*) as c FROM home_work WHERE branch=? AND semester=?').get(branch, semester).c;
    const exams = getStatement(`SELECT * FROM exams WHERE (branch=? OR branch='all') AND (semester=? OR semester='all') ORDER BY exam_date`).all(branch, String(semester));
    res.render('report', { user: req.session.user, profile, attend, marks, cgpa, subA, subHW, tA, tHW, exams });
});


app.listen(port, () => console.log(`✅  ClassMate+ v3 → http://localhost:${port}`));
