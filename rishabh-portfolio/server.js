require('dotenv').config();
const express = require('express');
const session = require('express-session');
const multer = require('multer');
const ExcelJS = require('exceljs');
const fs = require('fs-extra');
const path = require('path');
const bodyParser = require('body-parser');

const app = express();

// Middleware
app.use(express.static('public'));
app.use(bodyParser.json());
app.use(bodyParser.urlencoded({ extended: true }));
app.use(session({
    secret: process.env.SESSION_SECRET,
    resave: false,
    saveUninitialized: true
}));

// Ensure directories exist
fs.ensureDirSync(path.join(__dirname, 'data'));
fs.ensureDirSync(path.join(__dirname, 'public', 'uploads'));

// Multer Config for Image Uploads
const storage = multer.diskStorage({
    destination: (req, file, cb) => cb(null, 'public/uploads/'),
    filename: (req, file, cb) => cb(null, Date.now() + path.extname(file.originalname))
});
const upload = multer({ storage: storage });

// --- AUTH MIDDLEWARE ---
const isAdmin = (req, res, next) => {
    if (req.session.isAdmin) return next();
    res.redirect('/admin-login');
};

// --- ROUTES ---

// 1. Serve Pages
app.get('/', (req, res) => res.sendFile(path.join(__dirname, 'public', 'index.html')));
app.get('/admin-login', (req, res) => res.sendFile(path.join(__dirname, 'public', 'admin.html')));

// 2. Admin Login Logic
app.post('/admin/login', (req, res) => {
    const { username, password } = req.body;
    if (username === process.env.ADMIN_USERNAME && password === process.env.ADMIN_PASSWORD) {
        req.session.isAdmin = true;
        res.json({ success: true });
    } else {
        res.status(401).json({ success: false, message: 'Invalid Credentials' });
    }
});

app.get('/admin/logout', (req, res) => {
    req.session.destroy();
    res.redirect('/admin-login');
});

// 3. Admin Dashboard Data API
app.get('/api/admin/data', isAdmin, async (req, res) => {
    try {
        // Load Portfolio JSON
        const portfolioData = await fs.readJson(path.join(__dirname, 'data', 'portfolio.json'), { throws: false }) || [];
        
        // Load Excel for Contact Messages
        const workbook = new ExcelJS.Workbook();
        const excelPath = path.join(__dirname, 'data', 'contact_messages.xlsx');
        let messages = [];
        
        if (await fs.pathExists(excelPath)) {
            await workbook.xlsx.readFile(excelPath);
            const worksheet = workbook.getWorksheet('Messages');
            worksheet.eachRow((row, rowNumber) => {
                if (rowNumber > 1) { // Skip header
                    messages.push(row.values);
                }
            });
        }

        res.json({ portfolio: portfolioData, messages: messages });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// 4. Upload Thumbnail
app.post('/api/admin/upload', isAdmin, upload.single('thumbnail'), async (req, res) => {
    if (!req.file) return res.status(400).json({ error: 'No file uploaded' });

    const { category } = req.body;
    const newItem = {
        id: Date.now(),
        filename: req.file.filename,
        category: category || 'General',
        date: new Date().toISOString()
    };

    const portfolioPath = path.join(__dirname, 'data', 'portfolio.json');
    let portfolio = await fs.readJson(portfolioPath, { throws: false }) || [];
    portfolio.unshift(newItem); // Add to top
    await fs.writeJson(portfolioPath, portfolio);

    res.json({ success: true, item: newItem });
});

// 5. Delete Thumbnail
app.delete('/api/admin/delete/:id', isAdmin, async (req, res) => {
    const id = parseInt(req.params.id);
    const portfolioPath = path.join(__dirname, 'data', 'portfolio.json');
    let portfolio = await fs.readJson(portfolioPath, { throws: false }) || [];

    const itemToDelete = portfolio.find(p => p.id === id);
    if (itemToDelete) {
        // Delete file from filesystem
        await fs.remove(path.join(__dirname, 'public', 'uploads', itemToDelete.filename));
        // Remove from JSON
        portfolio = portfolio.filter(p => p.id !== id);
        await fs.writeJson(portfolioPath, portfolio);
        res.json({ success: true });
    } else {
        res.status(404).json({ error: 'Item not found' });
    }
});

// 6. Download Excel
app.get('/api/admin/download/excel', isAdmin, (req, res) => {
    const file = path.join(__dirname, 'data', 'contact_messages.xlsx');
    res.download(file);
});

// 7. Public API: Get Portfolio
app.get('/api/portfolio', async (req, res) => {
    const portfolio = await fs.readJson(path.join(__dirname, 'data', 'portfolio.json'), { throws: false }) || [];
    res.json(portfolio);
});

// 8. Contact Form Submission
app.post('/api/contact', async (req, res) => {
    const { name, email, message } = req.body;
    const timestamp = new Date().toLocaleString();

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Messages');
    
    // Define Columns
    worksheet.columns = [
        { header: 'Name', key: 'name', width: 30 },
        { header: 'Email', key: 'email', width: 30 },
        { header: 'Message', key: 'message', width: 50 },
        { header: 'Date & Time', key: 'date', width: 30 }
    ];

    const excelPath = path.join(__dirname, 'data', 'contact_messages.xlsx');

    // If file exists, load data
    if (await fs.pathExists(excelPath)) {
        await workbook.xlsx.readFile(excelPath);
    }

    // Add Row
    worksheet.addRow({ name, email, message, date: timestamp });

    // Save
    await workbook.xlsx.writeFile(excelPath);

    res.json({ success: true, message: 'Message received!' });
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server running on port ${PORT}`));