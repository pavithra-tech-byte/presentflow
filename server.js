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

// Helper: Parse PPTX for text per slide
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
    const options = {
        pagerender: function(pageData) {
            return pageData.getTextContent()
                .then(function(textContent) {
                    let lastY, text = '';
                    for (let item of textContent.items) {
                        if (lastY == item.transform[5] || !lastY){
                            text += item.str;
                        } else {
                            text += '\n' + item.str;
                        }    
                        lastY = item.transform[5];
                    }
                    return text;
                });
        }
    };

    // pdf-parse doesn't natively return an array of pages easily without a trick.
    // We'll use a simpler version or just return the text data.
    const data = await pdf(dataBuffer);
    // Since pdf-parse is limited for page-by-page without complex hacks, 
    // we'll split by common page break indicators or just return the whole text.
    // For this implementation, we'll try to split by some heuristic or just 
    // let it be one "giant" slide if we can't accurately split.
    // IMPROVEMENT: pdf-parse's 'text' property is the full string.
    return data.text.split(/\f|\n\s*\n/).filter(t => t.trim().length > 0);
}

const { spawn } = require('child_process');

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
        // Remove all non-alphanumeric chars except the dot
        const safeBase = path.basename(file.originalname, ext).replace(/[^a-zA-Z0-9]/g, '');
        cb(null, `${uniqueSuffix}${safeBase}${ext}`);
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

        // Construct the public URL for the uploaded file
        // Pinggy URLs provide a clean path for Microsoft Viewer
        const fileUrl = `${activeTunnelUrl}/uploads/${req.file.filename}`;
        
        // Construct the Microsoft Office Viewer URL
        const viewerUrl = `https://view.officeapps.live.com/op/view.aspx?src=${encodeURIComponent(fileUrl)}`;

        console.log(`[Success] Publicly accessible at: ${fileUrl}`);

        res.json({
            success: true,
            filename: req.file.originalname,
            localPath: `/uploads/${req.file.filename}`,
            publicUrl: fileUrl,
            viewerUrl: viewerUrl,
            extractedText: extractedText
        });
    } catch (err) {
        console.error('[Error]:', err);
        res.status(500).json({ error: 'Processing failed.' });
    }
});

// Cloudflare Tunnel (TryCloudflare) - The most robust option for cloud viewers
const startTunnel = () => {
    console.log('🚀 Launching public tunnel (Cloudflare)...');
    
    // trycloudflare.com URLs have zero interstitial pages, making them 
    // perfect for Microsoft Office Online and Google Docs viewers.
    const tunnelCommand = 'npx -y cloudflared tunnel --url http://localhost:3000';
    
    console.log(`[Executing]: ${tunnelCommand}`);
    const tunnel = spawn(tunnelCommand, [], { shell: true });

    tunnel.stdout.on('data', (data) => {
        const output = data.toString();
        // Cloudflare output contains the URL in a specific format
        const match = output.match(/https:\/\/[a-z0-9-]+\.trycloudflare\.com/i);
        if (match && !activeTunnelUrl) {
            activeTunnelUrl = match[0];
            console.log(`\n========================================`);
            console.log(`🌍 PUBLIC URL ACTIVE: ${activeTunnelUrl}`);
            console.log(`✅ Cloud-native previewing enabled.`);
            console.log(`========================================\n`);
        }
    });

    tunnel.stderr.on('data', (data) => {
        const errOutput = data.toString();
        // Cloudflared logs almost everything to stderr
        const match = errOutput.match(/https:\/\/[a-z0-9-]+\.trycloudflare\.com/i);
        if (match && !activeTunnelUrl) {
            activeTunnelUrl = match[0];
            console.log(`\n========================================`);
            console.log(`🌍 PUBLIC URL ACTIVE: ${activeTunnelUrl}`);
            console.log(`✅ Cloud-native previewing enabled.`);
            console.log(`========================================\n`);
        }
    });

    tunnel.on('error', (err) => {
        console.error('❌ Failed to start tunnel process:', err);
    });

    tunnel.on('close', (code) => {
        if (code !== 0) {
            console.log(`Tunnel process exited with code ${code}. Restarting in 5s...`);
            activeTunnelUrl = '';
            setTimeout(startTunnel, 5000);
        }
    });
};

app.listen(PORT, () => {
    console.log(`\n✅ Backend internal: http://localhost:${PORT}`);
    startTunnel();
});
