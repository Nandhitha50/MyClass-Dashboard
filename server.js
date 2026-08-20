// server.js
const express = require('express');
const Database = require('better-sqlite3');
const path = require('path');
const session = require('express-session');
const multer = require('multer');
const fs = require('fs');

const app = express();

// Using better-sqlite3 for synchronous operations
const db = new Database('./database.db');
const port = 3000;

// Define the path for the uploads directory
const uploadsDir = path.join(__dirname, 'uploads');
if (!fs.existsSync(uploadsDir)) {
    fs.mkdirSync(uploadsDir);
    console.log('Created the uploads directory.');
}

// Configure storage for Multer
const storage = multer.diskStorage({
    destination: function (req, file, cb) {
        cb(null, uploadsDir);
    },
    filename: function (req, file, cb) {
        cb(null, file.fieldname + '-' + Date.now() + path.extname(file.originalname));
    }
});
const upload = multer({ storage: storage });

// Create all tables if they don't exist
db.exec(`
    CREATE TABLE IF NOT EXISTS signup (
        regnum TEXT PRIMARY KEY,
        sname TEXT,
        batch INTEGER,
        branch TEXT,
        semester INTEGER,
        email TEXT,
        mobileno INTEGER,
        password TEXT,
        type TEXT
    );
    CREATE TABLE IF NOT EXISTS assignment (
        sno INTEGER PRIMARY KEY,
        branch TEXT,
        semester INTEGER,
        course_code TEXT,
        course_name TEXT,
        title TEXT,
        content TEXT,
        dead_line TEXT,
        remarks TEXT,
        assigned_date TEXT
    );
    CREATE TABLE IF NOT EXISTS home_work (
        sno TEXT PRIMARY KEY,
        branch TEXT,
        semester TEXT,
        course_code TEXT,
        course_name TEXT,
        title TEXT,
        content TEXT,
        remarks TEXT,
        assigned_date TEXT
    );
    CREATE TABLE IF NOT EXISTS event (
        sno TEXT PRIMARY KEY,
        event_name TEXT,
        event_date TEXT,
        duration TEXT,
        type TEXT,
        staff_coardinator TEXT,
        circular_image TEXT
    );
    CREATE TABLE IF NOT EXISTS notes (
        sno TEXT PRIMARY KEY,
        branch TEXT,
        semester TEXT,
        course_code TEXT,
        course_name TEXT,
        title TEXT,
        material TEXT,
        uploaded_date TEXT
    );
`);

// Middleware
app.use(express.urlencoded({ extended: true }));
app.use(express.json());
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));
app.use(express.static("public"));
app.use('/uploads', express.static(uploadsDir));

// Session middleware
app.use(session({
    secret: 'yourSecretKey123',
    resave: false,
    saveUninitialized: false,
    cookie: { maxAge: 1000 * 60 * 60 } // 1 hour
}));

// Middleware to check for login
function isLoggedIn(req, res, next) {
    if (req.session.user) return next();
    res.redirect('/login');
}

// Home page
app.get('/', (req, res) => {
    res.render('homepage');
});

// ===== SIGNUP =====
app.get('/signup', (req, res) => {
    res.render('signup', { errors: [] });
});

app.post('/signup', (req, res) => {
    const { regnum, sname, batch, branch, semester, email, mobileno, password, type } = req.body;
    try {
        const stmt = db.prepare(`
            INSERT INTO signup (regnum, sname, batch, branch, semester, email, mobileno, password, type)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        `);
        stmt.run(regnum, sname, batch, branch, semester, email, mobileno, password, type);
        res.redirect('/login');
    } catch (err) {
        if (err.message.includes("UNIQUE constraint failed")) {
            return res.render('signup', { errors: ["Register number already exists"] });
        }
        res.status(500).send("Database error: " + err.message);
    }
});

// ===== LOGIN =====
app.get('/login', (req, res) => {
    res.render('login', { errors: [] });
});

app.post('/login', (req, res) => {
    const { regnum, password } = req.body;
    const errors = [];
    if (!regnum || !password) errors.push("Register number and password are required");

    if (errors.length > 0) {
        return res.render('login', { errors });
    }

    try {
        const user = db.prepare(`SELECT * FROM signup WHERE regnum = ? AND password = ?`).get(regnum, password);
        if (user) {
            req.session.user = {
                regnum: user.regnum,
                sname: user.sname,
                branch: user.branch,
                semester: user.semester,
                type: user.type
            };
            console.log("✅ Login successful for:", user.sname);
            return res.redirect("/collegedashboard1");
        } else {
            return res.render('login', { errors: ["Invalid register number or password"] });
        }
    } catch (err) {
        res.status(500).send("Database error: " + err.message);
    }
});

// ===== DASHBOARD =====
app.get('/collegedashboard1', isLoggedIn, (req, res) => {
    const { branch, semester, type } = req.session.user;
    try {
        const notes = db.prepare("SELECT * FROM notes WHERE branch=? AND semester=?").all(branch, semester);
        const assignment = db.prepare("SELECT * FROM assignment WHERE branch=? AND semester=?").all(branch, semester);
        const events = db.prepare("SELECT * FROM event WHERE type=?").all(type);
        const home_work = db.prepare("SELECT * FROM home_work WHERE branch=? AND semester=?").all(branch, semester);

        res.render("collegedashboard1", {
            user: req.session.user,
            notes,
            assignment,
            events,
            home_work
        });
    } catch (err) {
        res.status(500).send("Error fetching dashboard data: " + err.message);
    }
});

// ===== HOMEWORK ROUTES =====
app.get('/home_work', isLoggedIn, (req, res) => {
    try {
        const home_works = db.prepare('SELECT * FROM home_work ORDER BY assigned_date DESC').all();
        res.render('home_work', { home_works, user: req.session.user });
    } catch (error) {
        res.status(500).send('Error fetching homework: ' + error.message);
    }
});

app.post('/home_work', isLoggedIn, upload.single('content'), (req, res) => {
    // ... (your existing checks)

    // Extract fields from the form body
    const { branch, semester, course_code, course_name, title, remarks, assigned_date } = req.body;
    const content = req.file ? req.file.filename : null;

    // Generate 'sno' here on the server
    const sno = Date.now().toString();

    // Check if the required fields are present
    if (!branch || !semester || !course_code || !course_name || !title || !assigned_date || !content) {
        return res.status(400).send('All required fields must be filled.');
    }
    
    try {
        const stmt = db.prepare(`
            INSERT INTO home_work (sno, branch, semester, course_code, course_name, title, content, remarks, assigned_date)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        `);
        stmt.run(sno, branch, semester, course_code, course_name, title, content, remarks, assigned_date);
        res.redirect('/home_work');
    } catch (error) {
        res.status(500).send('Error uploading homework: ' + error.message);
    }
});
// DELETE homework (faculty only)
app.post('/home_work/delete/:sno', isLoggedIn, (req, res) => {
    if (req.session.user.type !== 'faculty') {
        return res.status(403).json({ success: false, message: 'Access Denied: Only faculty can delete homework.' });
    }
    const { sno } = req.params;
    try {
        const stmt = db.prepare('DELETE FROM home_work WHERE sno = ?');
        const result = stmt.run(sno);
        if (result.changes > 0) {
            res.redirect('/home_work');
        } else {
            res.status(404).send("Homework not found");
        }
    } catch (error) {
        res.status(500).send("Error deleting homework: " + error.message);
    }
});

// ===== ASSIGNMENT ROUTES =====
app.get('/assignment', isLoggedIn, (req, res) => {
    try {
        const assignments = db.prepare('SELECT * FROM assignment ORDER BY assigned_date DESC').all();
        res.render('assignment', { user: req.session.user, assignments });
    } catch (error) {
        res.status(500).send('Error fetching assignments: ' + error.message);
    }
});



// ===== EVENT ROUTES =====
app.get('/event', isLoggedIn, (req, res) => {
    try {
        const events = db.prepare("SELECT * FROM event").all();
        res.render("event", { user: req.session.user, events });
    } catch (err) {
        res.status(500).send("Error fetching events: " + err.message);
    }
});

// ASSIGNMENT UPLOAD (faculty only)
// Add this new route to your server.js
app.post('/event', isLoggedIn, upload.single('circular_image'), (req, res) => {
    if (req.session.user.type !== 'faculty') {
        return res.status(403).send('Access Denied: Only faculty can add events.');
    }

    const { event_name, event_date, duration, type, staff_coardinator } = req.body;
    const circular_image = req.file ? req.file.filename : null;

    if (!event_name || !event_date || !duration || !type || !staff_coardinator || !circular_image) {
        return res.status(400).send("All event details and a circular image are required.");
    }

    try {
        const stmt = db.prepare(`
            INSERT INTO event (sno, event_name, event_date, duration, type, staff_coardinator, circular_image)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        `);
        const sno = Date.now().toString(); // Or a more robust unique ID
        stmt.run(sno, event_name, event_date, duration, type, staff_coardinator, circular_image);
        res.redirect('/event');
    } catch (error) {
        res.status(500).send("Error adding event: " + error.message);
    }
});
app.post('/event/delete/:sno', isLoggedIn, (req, res) => {
    if (req.session.user.type !== 'faculty') {
        return res.status(403).send("Access denied");
    }
    try {
        db.prepare("DELETE FROM event WHERE sno = ?").run(req.params.sno);
        res.redirect('/event');
    } catch (err) {
        res.status(500).send("Error deleting event: " + err.message);
    }
});

// ===== OTHER ROUTES =====
// ================== NOTES ==================
// NOTES UPLOAD (faculty only)
app.post('/notes', isLoggedIn, upload.single('material'), (req, res) => {
    if (req.session.user.type !== 'faculty') {
        return res.status(403).send('Access Denied: Only faculty can upload notes.');
    }

    const { branch, semester, course_code, course_name, title, uploaded_date } = req.body;
    const filePath = req.file ? req.file.filename : null;

    if (!branch || !semester || !course_code || !course_name || !title || !filePath) {
        return res.status(400).send("All fields are required, including a file upload.");
    }

    try {
        const stmt = db.prepare(`
            INSERT INTO notes (sno, branch, semester, course_code, course_name, title, material, uploaded_date)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        `);

        // Generate sno as timestamp (since you set TEXT PRIMARY KEY)
        const sno = Date.now().toString();

        stmt.run(sno, branch, semester, course_code, course_name, title, filePath, uploaded_date);
        res.redirect('/notes');
    } catch (error) {
        res.status(500).send("Error uploading notes: " + error.message);
    }
});
// Faculty: Delete Note
app.post('/notes/delete/:sno', isLoggedIn, (req, res) => {
    if (req.session.user.type !== "faculty") {
        return res.status(403).send("Unauthorized");
    }

    try {
        db.prepare(`DELETE FROM notes WHERE sno = ?`).run(req.params.sno);
        res.redirect('/notes');
    } catch (err) {
        res.status(500).send("Error deleting note: " + err.message);
    }
});


// Corrected app.get('/notes') route
app.get('/notes', isLoggedIn, (req, res) => {
    try {
        const notes = db.prepare("SELECT * FROM notes").all(); // <-- Changed 'events' to 'notes'
        res.render("notes", { user: req.session.user, notes }); // <-- Now passing 'notes'
    } catch (err) {
        res.status(500).send("Error fetching notes: " + err.message);
    }
});



app.get("/time_table", isLoggedIn, (req, res) => {
    res.render("time_table", { user: req.session.user });
});

app.get("/contact", isLoggedIn, (req, res) => {
    res.render("contact", { user: req.session.user });
});

// ===== LOGOUT =====
app.get('/logout', (req, res) => {
    req.session.destroy();
    res.redirect('/login');
});

// ===== START SERVER =====
app.listen(port, () => console.log(`Server running at http://localhost:${port}`));

//To start your Node.js server, use this command in your project directory (same location as server.js): node server.js
//After starting, your server will run at: http://localhost:3000