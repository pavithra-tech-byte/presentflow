const express = require('express');
const multer = require('multer');
const cors = require('cors');
const localtunnel = require('localtunnel');
const path = require('path');
const fs = require('fs');

const app = express();
const PORT = 3000;

// Middleware
app.use(cors());
app.use(express.static(path.join(__dirname))); // Serve all root files for the frontend
app.use('/uploads', express.static(path.join(__dirname, 'uploads'))); // Explicitly serve uploads

// Store active tunnel URL
let activeTunnelUrl = '';

// Setup Multer Storage for Uploads
const storage = multer.diskStorage({
    destination: (req, file, cb) => {
        const uploadDir = path.join(__dirname, 'uploads');
        if (!fs.existsSync(uploadDir)) {
            fs.mkdirSync(uploadDir, { recursive: true });
        }
        cb(null, uploadDir);
    },
    filename: (req, file, cb) => {
        // Create unique safe filenames
        const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9);
        const safeName = file.originalname.replace(/[^a-zA-Z0-9.\-]/g, '_');
        cb(null, uniqueSuffix + '-' + safeName);
    }
});

const upload = multer({ 
    storage: storage,
    limits: { fileSize: 50 * 1024 * 1024 } // 50MB Limit
});

// Upload Endpoint
app.post('/api/upload', upload.single('presentation'), (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'No file uploaded' });
    }

    if (!activeTunnelUrl) {
        return res.status(503).json({ error: 'Public tunnel is not yet ready. Try again in a moment.' });
    }

    // Construct the public URL for the uploaded file
    const fileUrl = `${activeTunnelUrl}/uploads/${req.file.filename}`;
    
    // Construct the Microsoft Office Viewer URL
    const viewerUrl = `https://view.officeapps.live.com/op/embed.aspx?src=${encodeURIComponent(fileUrl)}`;

    console.log(`[Upload Success] File: ${req.file.originalname} -> Public URL: ${fileUrl}`);

    res.json({
        success: true,
        filename: req.file.originalname,
        localPath: `/uploads/${req.file.filename}`,
        publicUrl: fileUrl,
        viewerUrl: viewerUrl
    });
});

// Start Server & Localtunnel
app.listen(PORT, async () => {
    console.log(`\nLocal server running on http://localhost:${PORT}`);
    
    try {
        console.log('Establishing public tunnel...');
        const tunnel = await localtunnel({ port: PORT });
        
        activeTunnelUrl = tunnel.url;
        console.log(`\n========================================`);
        console.log(`🚀 PUBLIC TUNNEL ACTIVE: ${activeTunnelUrl}`);
        console.log(`========================================\n`);

        tunnel.on('close', () => {
            console.log('Tunnel forcefully closed.');
            activeTunnelUrl = '';
        });
        
    } catch (err) {
        console.error('Failed to establish localtunnel:', err);
    }
});
