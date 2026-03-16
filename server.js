const express = require('express');
const multer = require('multer');
const cors = require('cors');
const localtunnel = require('localtunnel');
const path = require('path');
const fs = require('fs');
const pdf = require('pdf-parse');
const JSZip = require('jszip');
const xml2js = require('xml2js');

const app = express();
const PORT = 3000;

// Middleware
app.use(cors());
app.use(express.static(path.join(__dirname))); // Serve all root files for the frontend
app.use('/uploads', express.static(path.join(__dirname, 'uploads'))); // Explicitly serve uploads
app.use(express.json()); // Support JSON bodies

// Application Name to Command Mapping
const appCommands = {
    "chrome": "start chrome",
    "visual studio code": "code",
    "vs code": "code",
    "powerpoint": "start powerpnt",
    "notepad": "notepad",
    "calculator": "calc"
};

// Launch App Endpoint
app.post('/launch-app', (req, res) => {
    const { appName } = req.body;
    console.log(`[Voice] Request to launch: ${appName}`);

    const command = appCommands[appName.toLowerCase()];

    if (command) {
        exec(command, (error) => {
            if (error) {
                console.error(`Launch Error: ${error}`);
                return res.status(500).json({ error: "Failed to launch app" });
            }
            res.json({ success: true, message: `Launched ${appName}` });
        });
    } else {
        res.status(400).json({ error: "App not supported" });
    }
});
async function parsePPTX(filePath) {
    const data = fs.readFileSync(filePath);
    const zip = await JSZip.loadAsync(data);
    const slides = [];

    // Find all slide files
    const slideFiles = Object.keys(zip.files).filter(name => name.startsWith('ppt/slides/slide') && name.endsWith('.xml'));

    // Sort slides numerically (slide1.xml, slide2.xml, ...)
    slideFiles.sort((a, b) => {
        const numA = parseInt(a.match(/slide(\d+)\.xml/)[1]);
        const numB = parseInt(b.match(/slide(\d+)\.xml/)[1]);
        return numA - numB;
    });

    for (const slideFile of slideFiles) {
        const content = await zip.file(slideFile).async('string');
        const parser = new xml2js.Parser();
        const result = await parser.parseStringPromise(content);

        let slideText = "";
        // Deep search for text nodes (a:t)
        const walk = (obj) => {
            if (obj && typeof obj === 'object') {
                for (const key in obj) {
                    if (key === 'a:t' || key === 't') {
                        const text = obj[key][0];
                        if (typeof text === 'string') slideText += text + " ";
                        else if (text._) slideText += text._ + " ";
                    } else {
                        walk(obj[key]);
                    }
                }
            }
        };
        walk(result);
        slides.push(slideText.trim());
    }
    return slides;
}

// Helper: Parse PDF for text per page
async function parsePDF(filePath) {
    const dataBuffer = fs.readFileSync(filePath);
    const pages = [];

    // Config object with a custom render function to parse each page individually
    const options = {
        pagerender: function (pageData) {
            return pageData.getTextContent()
                .then(function (textContent) {
                    let lastY, text = '';
                    for (let item of textContent.items) {
                        if (lastY == item.transform[5] || !lastY) {
                            text += item.str;
                        } else {
                            text += '\n' + item.str;
                        }
                        lastY = item.transform[5];
                    }
                    pages.push(text.trim());
                    return text;
                });
        }
    };

    try {
        await pdf(dataBuffer, options);
        // Clean and return populated array
        return pages.filter(t => t.length > 0);
    } catch (e) {
        console.error("PDF Parsing Error:", e);
        return [];
    }
}

const { spawn, exec } = require('child_process');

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
        // Create unique safe filenames - extremely restrictive for cloud service fetchers
        const uniqueSuffix = Date.now();
        const ext = path.extname(file.originalname).toLowerCase();
        // Remove ALL non-alphanumeric characters to be maximum safe for Microsoft/Google viewers
        const safeBase = path.basename(file.originalname, ext).replace(/[^a-zA-Z0-9]/g, '');
        // Ensure filename isn't empty after stripping
        const finalBase = safeBase || 'presentation';
        cb(null, `${uniqueSuffix}${finalBase}${ext}`);
    }
});

const upload = multer({
    storage: storage,
    limits: { fileSize: 50 * 1024 * 1024 } // 50MB Limit
});

// Upload Endpoint
app.post('/upload', upload.single('presentation'), async (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'No file uploaded' });
    }

    if (!activeTunnelUrl) {
        return res.status(503).json({ error: 'Public tunnel is still warming up. Please wait 5 seconds and try again.' });
    }

    try {
        const filePath = req.file.path;
        const fileExt = path.extname(req.file.originalname).toLowerCase();
        let extractedText = [];

        console.log(`[Processing] File: ${req.file.originalname}`);

        if (fileExt === '.pdf') {
            extractedText = await parsePDF(filePath);
        } else if (fileExt === '.pptx') {
            extractedText = await parsePPTX(filePath);
        }

        // Construct the dynamic redirect URLs
        // These point back to our own server, which will redirect to the latest tunnel URL
        const viewerUrl = `/view-presentation/office/${req.file.filename}`;
        const altViewerUrl = `/view-presentation/google/${req.file.filename}`;

        console.log(`[Success] File uploaded: ${req.file.filename}`);
        console.log(`[Status] Active Tunnel: ${activeTunnelUrl || 'None (Warming up...)'}`);

        res.json({
            success: true,
            filename: req.file.originalname,
            localPath: `/uploads/${req.file.filename}`,
            publicUrl: `${activeTunnelUrl}/uploads/${req.file.filename}`,
            viewerUrl: viewerUrl,
            altViewerUrl: altViewerUrl,
            extractedText: extractedText
        });
    } catch (err) {
        console.error('[Error]:', err);
        res.status(500).json({ error: 'Processing failed.' });
    }
});

// Dynamic Redirect Endpoint
// This ensures that even if the tunnel restarts, the viewer link stays valid
app.get('/view-presentation/:type/:filename', (req, res) => {
    const { type, filename } = req.params;
    const queryString = req.url.split('?')[1] || ''; // Capture wdSlideIndex etc.

    if (!activeTunnelUrl) {
        return res.status(503).send("<h1>Tunnel Warming Up</h1><p>The public tunnel is being established. Please refresh in 5 seconds.</p><script>setTimeout(() => location.reload(), 5000)</script>");
    }

    const fileUrl = `${activeTunnelUrl}/uploads/${filename}`;
    let redirectUrl = '';

    if (type === 'office') {
        redirectUrl = `https://view.officeapps.live.com/op/embed.aspx?src=${encodeURIComponent(fileUrl)}`;
        if (queryString) redirectUrl += `&${queryString}`;
    } else {
        redirectUrl = `https://docs.google.com/viewer?url=${encodeURIComponent(fileUrl)}&embedded=true`;
        if (queryString) redirectUrl += `&${queryString}`;
    }

    console.log(`[Redirect] Routing ${type} viewer request for ${filename} to tunnel`);
    res.redirect(redirectUrl);
});

// Setup Tunnel (localhost.run is most reliable for anonymous use)
const startTunnel = () => {
    console.log('🚀 Launching public tunnel (localhost.run)...');

    // nokey@localhost.run allows anonymous tunneling without SSH keys
    const tunnel = spawn('ssh', ['-R', '80:localhost:3000', 'nokey@localhost.run', '-o', 'StrictHostKeyChecking=no', '-T']);

    let urlFound = false;
    const processOutput = (data) => {
        const output = data.toString();
        process.stdout.write(output);

        // Match localhost.run or lhr.life domains, excluding admin links
        const match = output.match(/https?:\/\/(?!admin)[a-z0-9-]+\.lhr\.life/i) ||
            output.match(/https?:\/\/(?!admin)[a-z0-9-]+\.localhost\.run/i);

        if (match && !urlFound) {
            urlFound = true;
            // Force HTTPS for Microsoft Office Viewer compatibility
            activeTunnelUrl = match[0].replace('http://', 'https://');
            console.log(`\n========================================`);
            console.log(`🌍 PUBLIC URL ACTIVE: ${activeTunnelUrl}`);
            console.log(`✅ Cloud-native previewing enabled.`);
            console.log(`========================================\n`);
        }
    };

    tunnel.stdout.on('data', processOutput);
    tunnel.stderr.on('data', processOutput);

    tunnel.on('close', (code) => {
        console.log(`Tunnel closed (exit code ${code}). Restarting in 5s...`);
        activeTunnelUrl = '';
        urlFound = false;
        setTimeout(startTunnel, 5000);
    });
};

app.listen(PORT, () => {
    console.log(`\n✅ Backend internal: http://localhost:${PORT}`);
    // Brief delay to ensure port 3000 is fully bound before SSH connects
    setTimeout(startTunnel, 2000);
});
