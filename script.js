document.addEventListener('DOMContentLoaded', () => {
    console.log("PresentFlow Editor initialized.");

    // --- UI Button State & Functionalization ---
    let currentExtractedText = [];
    let currentPresentationId = null;
    let currentPreviewType = null;
    let currentPreviewUrl = null;
    let currentAltViewerUrl = null;
    let currentViewer = 'office';
    let currentActiveSlide = 1;

    // Save Button
    const saveBtn = document.querySelector('.action-btn i.fa-download').parentElement;
    saveBtn.addEventListener('click', () => {
        const state = {
            currentDefaultSlide,
            currentOfficeSlide,
            assets: assetsListContainer.innerHTML,
            extractedText: currentExtractedText
        };
        localStorage.setItem('presentflow_save_v1', JSON.stringify(state));
        logVoiceCommand("SYSTEM", "Project Saved Locally", "success");
        alert("Project saved successfully to local storage!");
    });

    // Share Button
    const shareBtn = document.querySelector('.action-btn i.fa-share-nodes').parentElement;
    shareBtn.addEventListener('click', () => {
        const activeAsset = assetsListContainer.querySelector('.asset-item:last-child');
        const url = activeAsset?.dataset?.publicUrl || window.location.href;
        navigator.clipboard.writeText(url).then(() => {
            logVoiceCommand("SYSTEM", "Share link copied to clipboard", "success");
            alert("Share link copied to clipboard: " + url);
        });
    });

    // Window Controls
    document.querySelector('.control.close')?.addEventListener('click', () => {
        if (confirm("Are you sure you want to close PresentFlow?")) window.close();
    });
    document.querySelector('.control.minimize')?.addEventListener('click', () => {
        document.body.style.opacity = document.body.style.opacity === '0' ? '1' : '0.2';
        setTimeout(() => document.body.style.opacity = '1', 800);
    });
    document.querySelector('.control.maximize')?.addEventListener('click', () => {
        if (!document.fullscreenElement) {
            document.documentElement.requestFullscreen().catch(() => { });
        } else {
            document.exitFullscreen().catch(() => { });
        }
    });

    // Present Button
    const presentBtn = document.querySelector('.primary-btn');
    presentBtn.addEventListener('click', () => {
        if (!document.fullscreenElement) {
            document.documentElement.requestFullscreen().catch(err => {
                alert(`Error attempting to enable full-screen mode: ${err.message}`);
            });
            // Ensure voice is on during presentation
            if (!isListening && recognition) {
                isListening = true;
                recognition.start();
            }
            logVoiceCommand("SYSTEM", "Presentation Mode Active", "success");
        } else {
            document.exitFullscreen();
        }
    });

    // Handle Resize/Fullscreen changes for continuous recognition
    document.addEventListener('fullscreenchange', () => {
        if (!document.fullscreenElement) {
            logVoiceCommand("SYSTEM", "Exited Presentation Mode", "success");
        } else {
            // Keep listening if we are in fullscreen
            if (!isListening && recognition) {
                isListening = true;
                try { recognition.start(); } catch (e) { }
            }
        }
    });

    // Tab Switching Logic
    const navTabs = document.querySelectorAll('.nav-tab');
    navTabs.forEach(tab => {
        tab.addEventListener('click', () => {
            navTabs.forEach(t => t.classList.remove('active'));
            tab.classList.add('active');
            const tabName = tab.textContent.trim();
            logVoiceCommand("SYSTEM", `Switched to ${tabName} view`, "success");

            const flowCanvas = document.querySelector('.flow-canvas');
            if (tabName !== 'Slides') {
                flowCanvas.style.filter = 'blur(4px) grayscale(50%)';
                flowCanvas.style.pointerEvents = 'none';

                // Show a placeholder overlay
                let overlay = document.getElementById('tab-placeholder-overlay');
                if (!overlay) {
                    overlay = document.createElement('div');
                    overlay.id = 'tab-placeholder-overlay';
                    overlay.style = 'position: absolute; top: 50%; left: 50%; transform: translate(-50%, -50%); background: rgba(15, 23, 42, 0.9); padding: 2rem; border-radius: 12px; border: 1px solid #334155; color: white; text-align: center; z-index: 1000; box-shadow: 0 20px 25px -5px rgba(0,0,0,0.5);';
                    document.querySelector('.app-container').appendChild(overlay);
                }
                overlay.innerHTML = `
                    <h2 style="margin-bottom: 1rem; color: var(--accent-blue); font-size: 1.5rem;">${tabName} Module</h2>
                    <p style="color: #94a3b8; margin-bottom: 2rem;">This module is currently being optimized for AI integration.</p>
                    <button id="return-to-slides" style="background: var(--accent-blue); color: white; border: none; padding: 0.5rem 1.5rem; border-radius: 6px; cursor: pointer; font-weight: 600;">Return to Flow Editor</button>
                `;
                overlay.querySelector('#return-to-slides').onclick = () => {
                    document.querySelector('.nav-tab:first-child').click();
                };
                overlay.style.display = 'block';
            } else {
                flowCanvas.style.filter = '';
                flowCanvas.style.pointerEvents = 'all';
                const overlay = document.getElementById('tab-placeholder-overlay');
                if (overlay) overlay.style.display = 'none';
            }
        });
    });

    // --- PDF / PPTX Upload Logic ---
    const pdfUpload = document.getElementById('pdf-upload');
    const defaultStageContent = document.getElementById('default-stage-content');
    const pdfStageContent = document.getElementById('pdf-stage-content');
    const pdfFrame = document.getElementById('pdf-frame');
    const imageFrame = document.getElementById('image-frame');
    const videoFrame = document.getElementById('video-frame');
    const assetsListContainer = document.getElementById('assets-list-container');

    function resetMediaFrames() {
        if (pdfFrame) pdfFrame.style.display = 'none';
        if (imageFrame) imageFrame.style.display = 'none';
        if (videoFrame) {
            videoFrame.style.display = 'none';
            videoFrame.pause();
        }
        if (pdfFrame) pdfFrame.src = '';
    }

    if (pdfUpload) {
        pdfUpload.addEventListener('change', async (event) => {
            const file = event.target.files[0];
            const loadingStageContent = document.getElementById('loading-stage-content');

            if (!file) return;

            // Reset text extraction and slide index for new upload
            currentExtractedText = [];
            currentActiveSlide = 1;

            if (file && (file.type === 'application/pdf' || file.name.match(/\.pdf$/i))) {
                // Handle local PDF preview (standard flow)
                const fileURL = URL.createObjectURL(file);
                currentPreviewType = 'pdf';
                currentPreviewUrl = fileURL;
                resetMediaFrames();
                pdfFrame.style.display = 'block';
                pdfFrame.src = fileURL + '#page=1';

                // Toggle view
                defaultStageContent.style.display = 'none';
                document.getElementById('office-stage-content').style.display = 'none';
                loadingStageContent.style.display = 'flex'; // Show loading while we ping backend for extraction

                // We still send to backend to get keywords/text extraction
                const formData = new FormData();
                formData.append('presentation', file);

                try {
                    const response = await fetch('http://localhost:3000/upload', {
                        method: 'POST',
                        body: formData
                    });
                    const data = await response.json();
                    if (data.success) {
                        currentExtractedText = data.extractedText || [];
                        logVoiceCommand("SYSTEM", `AI: Processed ${currentExtractedText.length} pages for keywords`, "success");
                    }
                } catch (e) {
                    console.warn("Backend extraction failed, AI keyword switching disabled for this file.");
                }

                loadingStageContent.style.display = 'none';
                pdfStageContent.style.display = 'block';

                // Add to assets list
                const newAsset = document.createElement('div');
                newAsset.className = 'asset-item';
                newAsset.innerHTML = `
                <div class="asset-card card-red">
                    <i class="fa-solid fa-file-pdf"></i>
                </div>
                <span class="asset-name" title="${file.name}">${file.name.length > 15 ? file.name.substring(0, 12) + '...' : file.name}</span>
            `;
                assetsListContainer.appendChild(newAsset);

                logVoiceCommand("SYSTEM", `Uploaded PDF: ${file.name}`, "success");
            } else if (file && file.name.match(/\.(ppt|pptx)$/i)) {
                // BACKEND UPLOAD FLOW FOR POWERPOINT FILES
                defaultStageContent.style.display = 'none';
                document.getElementById('office-stage-content').style.display = 'none';
                pdfStageContent.style.display = 'none';
                loadingStageContent.style.display = 'flex';

                const formData = new FormData();
                formData.append('presentation', file);

                try {
                    logVoiceCommand("SYSTEM", `Uploading & Analyzing ${file.name}...`, "loading");
                    const response = await fetch('http://localhost:3000/upload', {
                        method: 'POST',
                        body: formData
                    });

                    const data = await response.json();

                    if (response.ok && data.success) {
                        currentExtractedText = data.extractedText || [];
                        currentPreviewType = 'pptx';
                        currentPreviewUrl = data.viewerUrl;
                        currentAltViewerUrl = data.altViewerUrl;

                        resetMediaFrames();
                        pdfFrame.style.display = 'block';
                        // Render the public URL in the iframe via Microsoft Office Viewer
                        applySlideToFrame(1);

                        loadingStageContent.style.display = 'none';
                        pdfStageContent.style.display = 'block';

                        // Add a viewer toggle hint if it fails
                        logVoiceCommand("SYSTEM", `AI: Loaded ${currentExtractedText.length} slides. If slides don't load, try "Switch viewer" command.`, "success");

                        const newAsset = createAssetItem(file.name, data.publicUrl, 'pptx', data.viewerUrl, data.altViewerUrl, data.extractedText);
                        assetsListContainer.appendChild(newAsset);

                        // Automatically "insert" into flow by creating a node
                        createNodeForAsset(file.name, 'node-red');

                        logVoiceCommand("SYSTEM", `AI: Loaded ${currentExtractedText.length} slides. Voice switching active.`, "success");
                    } else {
                        throw new Error(data.error || "Server upload failed.");
                    }
                } catch (error) {
                    console.error("Upload Error:", error);
                    logVoiceCommand("SYSTEM", `Upload Failed: ${error.message}`, "error");
                    alert(`Failed to upload: ${error.message}`);
                    loadingStageContent.style.display = 'none';
                    defaultStageContent.style.display = 'block';
                }
            } else if (file && file.type.startsWith('image/')) {
                const fileURL = URL.createObjectURL(file);
                currentPreviewType = 'image';
                currentPreviewUrl = fileURL;
                resetMediaFrames();
                imageFrame.style.display = 'block';
                imageFrame.src = fileURL;

                defaultStageContent.style.display = 'none';
                document.getElementById('office-stage-content').style.display = 'none';
                loadingStageContent.style.display = 'none';
                pdfStageContent.style.display = 'block';

                const newAsset = document.createElement('div');
                newAsset.className = 'asset-item';
                newAsset.innerHTML = `
                <div class="asset-card card-yellow">
                    <i class="fa-solid fa-image"></i>
                </div>
                <span class="asset-name" title="${file.name}">${file.name.length > 15 ? file.name.substring(0, 12) + '...' : file.name}</span>
            `;
                assetsListContainer.appendChild(newAsset);
                logVoiceCommand("SYSTEM", `Uploaded Image: ${file.name}`, "success");

            } else if (file && file.type.startsWith('video/')) {
                const fileURL = URL.createObjectURL(file);
                currentPreviewType = 'video';
                currentPreviewUrl = fileURL;
                resetMediaFrames();
                videoFrame.style.display = 'block';
                videoFrame.src = fileURL;

                defaultStageContent.style.display = 'none';
                document.getElementById('office-stage-content').style.display = 'none';
                loadingStageContent.style.display = 'none';
                pdfStageContent.style.display = 'block';

                const newAsset = document.createElement('div');
                newAsset.className = 'asset-item';
                newAsset.innerHTML = `
                <div class="asset-card card-purple">
                    <i class="fa-solid fa-video"></i>
                </div>
                <span class="asset-name" title="${file.name}">${file.name.length > 15 ? file.name.substring(0, 12) + '...' : file.name}</span>
            `;
                assetsListContainer.appendChild(newAsset);
                logVoiceCommand("SYSTEM", `Uploaded Video: ${file.name}`, "success");

            } else if (file) {
                alert("Format not supported for AI analysis or viewing. Please use .pdf, .pptx, images, or videos.");
            }
        });
    }

    // --- Asset Management Helpers ---
    function createAssetItem(name, publicUrl, type, viewerUrl, altViewerUrl, extractedText) {
        const item = document.createElement('div');
        item.className = 'asset-item';
        item.style.cursor = 'pointer';
        item.dataset.publicUrl = publicUrl;
        item.dataset.type = type;
        item.dataset.viewerUrl = viewerUrl || '';
        item.dataset.altViewerUrl = altViewerUrl || '';
        item.dataset.extractedText = JSON.stringify(extractedText || []);

        const iconClass = type === 'pdf' ? 'fa-file-pdf' : (type === 'pptx' ? 'fa-file-powerpoint' : 'fa-file');
        const cardClass = type === 'pdf' ? 'card-red' : (type === 'pptx' ? 'card-red' : 'card-blue');

        item.innerHTML = `
            <div class="asset-card ${cardClass}">
                <i class="fa-solid ${iconClass}"></i>
            </div>
            <span class="asset-name" title="${name}">${name.length > 15 ? name.substring(0, 12) + '...' : name}</span>
        `;

        item.addEventListener('click', () => {
            switchToAsset(item);
        });

        return item;
    }

    function switchToAsset(assetElement) {
        const type = assetElement.dataset.type;
        const publicUrl = assetElement.dataset.publicUrl;
        const viewerUrl = assetElement.dataset.viewerUrl;
        const altViewerUrl = assetElement.dataset.altViewerUrl;
        const extractedText = JSON.parse(assetElement.dataset.extractedText || '[]');

        currentPreviewType = type;
        currentPreviewUrl = viewerUrl || publicUrl;
        currentAltViewerUrl = altViewerUrl;
        currentExtractedText = extractedText;
        currentActiveSlide = 1;

        resetMediaFrames();

        defaultStageContent.style.display = 'none';
        document.getElementById('office-stage-content').style.display = 'none';

        if (type === 'pptx' || type === 'pdf') {
            pdfFrame.style.display = 'block';
            applySlideToFrame(1);
            pdfStageContent.style.display = 'block';
        }

        logVoiceCommand("SYSTEM", `Switched to: ${assetElement.querySelector('.asset-name').textContent}`, "success");

        // Highlight active asset
        document.querySelectorAll('.asset-item').forEach(i => {
            i.style.border = 'none';
            i.style.transform = 'none';
        });
        assetElement.style.border = '2px solid var(--accent-blue)';
        assetElement.style.borderRadius = '8px';
        assetElement.style.transform = 'scale(1.05)';
    }

    function createNodeForAsset(name, colorClass) {
        const newNode = document.createElement('div');
        newNode.className = `node ${colorClass}`;
        // Position it below existing nodes
        const existingNodes = document.querySelectorAll('.node');
        const lastNode = existingNodes[existingNodes.length - 1];
        const top = lastNode ? parseInt(lastNode.style.top) + 110 : 130;

        newNode.style.top = `${top}px`;
        newNode.style.left = `210px`;
        newNode.style.width = '140px';
        newNode.innerHTML = `
            <i class="fa-solid ${name.toLowerCase().endsWith('.pdf') ? 'fa-file-pdf' : 'fa-file-powerpoint'}"></i> 
            ${name.length > 10 ? name.substring(0, 8) + '...' : name}
        `;

        graphNodesContainer.appendChild(newNode);
        attachNodeListeners(newNode);

        // Selection effect
        document.querySelectorAll('.node').forEach(n => n.classList.remove('active'));
        newNode.classList.add('active');
        logVoiceCommand("SYSTEM", `Inserted Node: ${name}`, "success");
    }

    // Attach listener to default asset
    const defaultAsset = document.getElementById('default-asset');
    if (defaultAsset) {
        defaultAsset.dataset.type = 'pdf';
        defaultAsset.dataset.publicUrl = 'Abstract.pdf';
        defaultAsset.dataset.extractedText = '[]';
        defaultAsset.addEventListener('click', () => switchToAsset(defaultAsset));
    }

    // --- Slide Navigation Helpers ---
    let currentOfficeSlide = 1;
    const totalOfficeSlides = 5;

    function updateOfficeSlideUI() {
        const titleContent = ['Introduction', 'Methodology', 'Data Analysis', 'Results', 'Conclusion'];
        document.getElementById('office-slide-indicator').textContent = `Slide ${currentOfficeSlide} / ${totalOfficeSlides}`;
        document.getElementById('office-slide-content').textContent = `Slide ${currentOfficeSlide}: ${titleContent[currentOfficeSlide - 1] || "Content"}`;
    }

    document.getElementById('office-prev-btn')?.addEventListener('click', () => {
        if (currentOfficeSlide > 1) { currentOfficeSlide--; updateOfficeSlideUI(); }
    });

    document.getElementById('office-next-btn')?.addEventListener('click', () => {
        if (currentOfficeSlide < totalOfficeSlides) { currentOfficeSlide++; updateOfficeSlideUI(); }
    });

    // --- Default / Mock State ---
    let currentDefaultSlide = 2;
    const totalDefaultSlides = 6;
    const defaultSlideData = [
        { title: 'Introduction', desc: 'Welcome to Research Deck 2026.' },
        { title: 'Abstract', desc: 'Core findings and data models.', showCharts: true },
        { title: 'Dataset', desc: '10,000 unique interaction points.' },
        { title: 'Demo', desc: 'Real-time simulation.', showCharts: true },
        { title: 'Analysis', desc: '42% efficiency improvement.', showCharts: true },
        { title: 'Conclusion', desc: 'Phase 3 rollout recommended.' }
    ];

    function updateDefaultSlideUI() {
        const currentData = defaultSlideData[currentDefaultSlide - 1];
        document.querySelector('#default-stage-content .slide-num').textContent = `Slide 0${currentDefaultSlide} / 0${totalDefaultSlides}`;
        document.querySelector('#default-stage-content .sc-title').textContent = currentData.title;
        document.querySelector('#default-stage-content .sc-desc').textContent = currentData.desc;
        const charts = document.querySelector('#default-stage-content .sc-charts');
        if (charts) charts.style.display = currentData.showCharts ? 'flex' : 'none';
    }

    function applySlideToFrame(pageNum) {
        if (currentPreviewType === 'pdf') {
            pdfFrame.src = currentPreviewUrl + '#page=' + pageNum;
        } else if (currentPreviewType === 'pptx') {
            if (currentViewer === 'office') {
                const divider = currentPreviewUrl.includes('?') ? '&' : '?';
                pdfFrame.src = currentPreviewUrl + divider + 'wdSlideIndex=' + pageNum;
            } else {
                // Google viewer doesn't support direct slide index via URL easily, 
                // but it's a good fallback for visibility
                pdfFrame.src = currentAltViewerUrl;
            }
        }
    }

    function handleNextSlide() {
        if (currentPreviewType) {
            const maxSlides = currentExtractedText.length || 999;
            if (currentActiveSlide < maxSlides) {
                currentActiveSlide++;
                applySlideToFrame(currentActiveSlide);
                return `Navigated to slide ${currentActiveSlide}`;
            }
            return "Already at the last slide.";
        } else if (defaultStageContent.style.display !== 'none') {
            if (currentDefaultSlide < totalDefaultSlides) { currentDefaultSlide++; updateDefaultSlideUI(); }
            return "Next slide";
        }
        return "Manual scroll required for active document.";
    }

    function handlePrevSlide() {
        if (currentPreviewType) {
            if (currentActiveSlide > 1) {
                currentActiveSlide--;
                applySlideToFrame(currentActiveSlide);
                return `Navigated to slide ${currentActiveSlide}`;
            }
            return "Already at the first slide.";
        } else if (defaultStageContent.style.display !== 'none') {
            if (currentDefaultSlide > 1) { currentDefaultSlide--; updateDefaultSlideUI(); }
            return "Previous slide";
        }
        return "Manual scroll required for active document.";
    }

    // --- Topic Navigation Mapping ---
    const slideTopics = {
        "title": 0,
        "abstract": 1,
        "introduction": 2,
        "methodology": 3,
        "results": 4,
        "conclusion": 5
    };

    function setCurrentIndex(index) {
        // App engine predominantly uses 1-based page numbers
        const pageNum = index + 1;
        if (currentPreviewType) {
            currentActiveSlide = pageNum;
            applySlideToFrame(currentActiveSlide);
        } else if (defaultStageContent.style.display !== 'none') {
            if (pageNum >= 1 && pageNum <= totalDefaultSlides) {
                currentDefaultSlide = pageNum;
                updateDefaultSlideUI();
            }
        } else {
            currentOfficeSlide = pageNum;
            updateOfficeSlideUI();
        }
    }

    // --- Voice Recognition & AI Logic ---
    const voiceBtns = [document.getElementById('toggle-voice-btn'), document.querySelector('.icon-btn.round')].filter(Boolean);
    const voiceLogContainer = document.getElementById('voice-log-container');
    const voiceInputPlaceholder = document.querySelector('.voice-input-area input');

    let isListening = false;
    let recognition = null;
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;

    if (SpeechRecognition) {
        recognition = new SpeechRecognition();
        recognition.continuous = true;
        recognition.interimResults = true;

        recognition.onerror = (event) => {
            console.error('Speech recognition error:', event.error);
            isListening = false;
            updateMicUI(false);
            if (event.error === 'not-allowed') {
                logVoiceCommand("SYSTEM", "Microphone access denied. Please allow mic permissions in your browser.", "error");
                alert("Microphone access is denied. Please click the permissions icon in your browser's address bar and allow microphone access.");
            } else if (event.error === 'network') {
                logVoiceCommand("SYSTEM", "Network error. Try the text input fallback.", "error");
            } else {
                logVoiceCommand("SYSTEM", `Voice API Error: ${event.error}`, "error");
            }
        };

        recognition.onstart = () => { isListening = true; updateMicUI(true); logVoiceCommand("SYSTEM", "AI Voice Control Active", "success"); };

        recognition.onresult = (event) => {
            let interimTranscript = '';
            let finalTranscript = '';
            for (let i = event.resultIndex; i < event.results.length; ++i) {
                if (event.results[i].isFinal) finalTranscript += event.results[i][0].transcript;
                else interimTranscript += event.results[i][0].transcript;
            }
            if (finalTranscript) {
                processCommand(finalTranscript);
            } else if (interimTranscript) {
                const lowerInterim = interimTranscript.trim().toLowerCase();
                if (lowerInterim.includes('next slide') || lowerInterim.includes('next page')) {
                    recognition.stop();
                    processCommand('next slide');
                } else if (lowerInterim.includes('previous slide') || lowerInterim.includes('go back')) {
                    recognition.stop();
                    processCommand('previous slide');
                }
            }
        };

        recognition.onend = () => { if (isListening) recognition.start(); else updateMicUI(false); };
    }

    function processCommand(text) {
        const lowerText = text.trim().toLowerCase();

        // Log the transcript to console for debugging as requested
        console.log("Transcript for debugging:", lowerText);

        let actionResult = "Listening...";
        let status = "success";

        // 1. Standard Explicit Commands (Highest Priority)
        if (lowerText.includes('next slide') || lowerText.includes('next page')) {
            actionResult = handleNextSlide();
            logVoiceCommand("USER", `"${text}"`, status, actionResult);
            return;
        } else if (lowerText.includes('previous slide') || lowerText.includes('previous page') || lowerText.includes('go back')) {
            actionResult = handlePrevSlide();
            logVoiceCommand("USER", `"${text}"`, status, actionResult);
            return;
        } else if (lowerText.includes('switch viewer') || lowerText.includes('change viewer')) {
            if (currentPreviewType === 'pptx') {
                currentViewer = currentViewer === 'office' ? 'google' : 'office';
                applySlideToFrame(currentActiveSlide);
                actionResult = `Switched to ${currentViewer} viewer.`;
            } else {
                actionResult = "Viewer switching only available for PowerPoint.";
            }
            logVoiceCommand("USER", `"${text}"`, status, actionResult);
            return;
        } else if (lowerText.includes('save project')) {
            saveBtn.click();
            actionResult = "Project locally saved.";
            logVoiceCommand("USER", `"${text}"`, status, actionResult);
            return;
        } else if (lowerText.includes('present') || lowerText.includes('full screen')) {
            presentBtn.click();
            actionResult = "Presentation mode started.";
            logVoiceCommand("USER", `"${text}"`, status, actionResult);
            return;
        } else if (lowerText.includes('close presentation') || lowerText.includes('exit presentation')) {
            if (document.fullscreenElement) {
                document.exitFullscreen();
                actionResult = "Presentation closed.";
            } else {
                actionResult = "Not in presentation mode.";
            }
            logVoiceCommand("USER", `"${text}"`, status, actionResult);
            return;
        }

        // 1.5 Topic Navigation Logic
        for (const [topic, index] of Object.entries(slideTopics)) {
            if (lowerText.includes(topic)) {
                setCurrentIndex(index);
                actionResult = `Navigated to topic: ${topic}`;
                logVoiceCommand("USER", `"${text}"`, status, actionResult);
                return;
            }
        }

        // 1.7 Application Switching Logic
        const appMapping = {
            "chrome": "chrome",
            "visual studio code": "visual studio code",
            "vs code": "vs code",
            "powerpoint": "powerpoint",
            "notepad": "notepad",
            "calculator": "calculator"
        };

        for (const [spokenName, internalName] of Object.entries(appMapping)) {
            if (lowerText.includes(`open ${spokenName}`) || lowerText.includes(`launch ${spokenName}`)) {
                actionResult = `Launching ${spokenName}...`;
                logVoiceCommand("USER", `"${text}"`, status, actionResult);
                
                fetch('http://localhost:3000/launch-app', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ appName: internalName })
                })
                .then(r => r.json())
                .then(data => {
                    if (data.success) {
                        logVoiceCommand("SYSTEM", `Successfully launched ${spokenName}`, "success");
                    } else {
                        logVoiceCommand("SYSTEM", `Failed to launch ${spokenName}: ${data.error}`, "error");
                    }
                })
                .catch(err => {
                    logVoiceCommand("SYSTEM", `Connection error: ${err.message}`, "error");
                });
                return;
            }
        }

        // 2. AI Keyword Search in extracted text
        if (currentExtractedText.length > 0) {
            let bestMatch = -1;
            let maxMatches = 0;
            const stopWords = ['the', 'and', 'is', 'in', 'to', 'of', 'it', 'that', 'on', 'for', 'with', 'as', 'this', 'was', 'at', 'by', 'an', 'be', 'from', 'or', 'are', 'which', 'what', 'slide', 'page', 'show', 'me', 'navigate', 'go'];
            const keywords = lowerText.split(/[\s]+/).filter(word => !stopWords.includes(word) && word.length > 3);

            if (keywords.length > 0) {
                for (let i = 0; i < currentExtractedText.length; i++) {
                    const slideText = currentExtractedText[i].toLowerCase();
                    let matchCount = 0;
                    for (const kw of keywords) {
                        if (slideText.includes(kw)) matchCount++;
                    }
                    if (matchCount > maxMatches) {
                        maxMatches = matchCount;
                        bestMatch = i;
                    }
                }

                if (bestMatch !== -1 && maxMatches > 0) {
                    const pageNum = bestMatch + 1;
                    if (currentActiveSlide !== pageNum) {
                        currentActiveSlide = pageNum;
                        actionResult = `AI: Content mapped to page ${pageNum}`;
                        logVoiceCommand("USER", `"${text}"`, "success", actionResult);
                        applySlideToFrame(pageNum);
                        return; // Early return to avoid double logging
                    } else {
                        return; // Already on this slide
                    }
                }
            }
        }

        // 3. Unrecognized Command
        logVoiceCommand("USER", `"${text}"`, status, "No actionable keyword detected.");
    }

    // Text Fallback (Offline/Manual mode)
    const sendBtn = document.querySelector('.send-btn');
    if (sendBtn && voiceInputPlaceholder) {
        const handleManualSubmit = () => {
            const val = voiceInputPlaceholder.value;
            if (val.trim()) {
                processCommand(val);
                voiceInputPlaceholder.value = '';
            }
        };
        sendBtn.addEventListener('click', handleManualSubmit);
        voiceInputPlaceholder.addEventListener('keypress', (e) => {
            if (e.key === 'Enter') handleManualSubmit();
        });
    }

    function updateMicUI(active) {
        voiceBtns.forEach(btn => btn.style.color = active ? 'var(--accent-red)' : '');
        voiceInputPlaceholder.placeholder = active ? "Listening for keywords..." : "Listening mode off.";
    }

    voiceBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            if (isListening) {
                isListening = false;
                recognition.stop();
            } else {
                try {
                    recognition.start();
                } catch (e) {
                    console.error("Failed to start voice recognition:", e);
                    logVoiceCommand("SYSTEM", "Failed to start Voice Recognition.", "error");
                    alert("Voice recognition could not be started. Check microphone permissions or try the text input below.");
                }
            }
        });
    });

    function logVoiceCommand(time, command, resultType, resultText = "") {
        const item = createLogItem(time, command, resultType, resultText);
        voiceLogContainer.insertBefore(item, voiceLogContainer.firstChild);
        if (voiceLogContainer.children.length > 6) voiceLogContainer.lastChild.remove();
    }

    function createLogItem(time, command, type, resultText) {
        const div = document.createElement('div');
        div.className = `voice-item past`;
        div.innerHTML = `
            <div class="vi-icon"><i class="fa-solid fa-microphone"></i></div>
            <div class="vi-content">
                <div class="vi-time">${time}</div>
                <div class="vi-command">${command}</div>
                <div class="vi-result ${type}">${resultText}</div>
            </div>
        `;
        return div;
    }

    function selectNodeByText(text) {
        document.querySelectorAll('.node').forEach(n => {
            if (n.textContent.toLowerCase().includes(text.toLowerCase())) {
                document.querySelectorAll('.node').forEach(node => node.classList.remove('active'));
                n.classList.add('active');
            }
        });
    }

    // --- Toolbar & Canvas Functionalities ---

    // Left Toolbar Toggle
    const toolBtns = document.querySelectorAll('.tool-btn');
    toolBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            toolBtns.forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            const icon = btn.querySelector('i');
            const toolName = icon.className.split('fa-')[1];
            logVoiceCommand("SYSTEM", `Tool Activated: ${toolName}`, "success");

            if (toolName === 'magnifying-glass') {
                document.querySelector('.assets-search input')?.focus();
            } else if (toolName === 'folder') {
                const assetsPanel = document.querySelector('.assets-panel');
                assetsPanel.style.display = assetsPanel.style.display === 'none' ? 'flex' : 'none';
            } else if (toolName === 'palette') {
                const canvas = document.querySelector('.flow-canvas');
                canvas.classList.toggle('canvas-light-mode');
                logVoiceCommand("SYSTEM", "Canvas Theme Toggled", "success");
            }
        });
    });

    // Canvas Header Buttons
    const canvasBtns = document.querySelectorAll('.canvas-header .btn');
    canvasBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            const btnText = btn.textContent.trim();
            logVoiceCommand("SYSTEM", `Triggered: ${btnText}`, "success");
            if (btnText === 'Grid') {
                const gridBg = document.querySelector('.grid-background');
                gridBg.style.opacity = gridBg.style.opacity === '0' ? '1' : '0';
            } else if (btnText.includes('Auto')) {
                // Auto-layout placeholder nodes
                const nodes = document.querySelectorAll('.node');
                nodes.forEach((node, idx) => {
                    node.style.top = `${130 + (idx * 110)}px`;
                    node.style.left = `210px`;
                });
            } else if (btnText.includes('100%')) {
                currentZoom = 1;
                document.querySelector('.graph-nodes').style.transform = `scale(1)`;
            }
        });
    });

    // Zoom Controls
    const zoomIn = document.querySelector('.zoom-controls button:first-child');
    const zoomOut = document.querySelector('.zoom-controls button:last-child');
    let currentZoom = 1;

    zoomIn?.addEventListener('click', () => {
        currentZoom += 0.1;
        document.querySelector('.graph-nodes').style.transform = `scale(${currentZoom})`;
        logVoiceCommand("SYSTEM", `Zoom In: ${Math.round(currentZoom * 100)}%`, "success");
    });

    zoomOut?.addEventListener('click', () => {
        if (currentZoom > 0.5) {
            currentZoom -= 0.1;
            document.querySelector('.graph-nodes').style.transform = `scale(${currentZoom})`;
            logVoiceCommand("SYSTEM", `Zoom Out: ${Math.round(currentZoom * 100)}%`, "success");
        }
    });

    // Assets Management
    const assetsTabs = document.querySelectorAll('.assets-tabs .tab');
    assetsTabs.forEach(tab => {
        tab.addEventListener('click', () => {
            assetsTabs.forEach(t => t.classList.remove('active'));
            tab.classList.add('active');
            logVoiceCommand("SYSTEM", `Asset Filter: ${tab.textContent.trim()}`, "success");
        });
    });

    const deleteBtn = document.querySelector('.delete-btn');
    deleteBtn?.addEventListener('click', () => {
        if (assetsListContainer.children.length > 0) {
            logVoiceCommand("SYSTEM", `Removed asset: ${assetsListContainer.lastElementChild.textContent.trim()}`, "error");
            assetsListContainer.lastElementChild.remove();
        } else {
            alert("No assets to delete.");
        }
    });

    // Search Assets
    const assetSearch = document.querySelector('.assets-search input');
    assetSearch?.addEventListener('input', (e) => {
        const query = e.target.value.toLowerCase();
        const items = assetsListContainer.querySelectorAll('.asset-item');
        items.forEach(item => {
            const name = item.querySelector('.asset-name').textContent.toLowerCase();
            item.style.display = name.includes(query) ? 'flex' : 'none';
        });
    });

    // Node Interaction
    const graphNodesContainer = document.querySelector('.graph-nodes');

    function attachNodeListeners(node) {
        node.addEventListener('click', (e) => {
            e.stopPropagation();
            document.querySelectorAll('.node').forEach(n => n.classList.remove('active'));
            node.classList.add('active');
            logVoiceCommand("SYSTEM", `Node Selected: ${node.textContent.trim()}`, "success");
        });
    }

    document.querySelectorAll('.node').forEach(attachNodeListeners);

    // New Node Button
    const newNodeBtn = document.querySelector('.node-add');
    newNodeBtn?.addEventListener('click', () => {
        const colors = ['node-blue', 'node-green', 'node-yellow', 'node-red', 'node-purple'];
        const randomColor = colors[Math.floor(Math.random() * colors.length)];
        const nodeName = prompt("Enter Node Name:", "New Step");

        if (nodeName) {
            const newNode = document.createElement('div');
            newNode.className = `node ${randomColor}`;
            // Random position near the button
            newNode.style.top = `${600}px`;
            newNode.style.left = `${Math.random() * 300 + 50}px`;
            newNode.style.width = '140px';
            newNode.innerHTML = `<i class="fa-solid fa-cube"></i> ${nodeName}`;

            graphNodesContainer.appendChild(newNode);
            attachNodeListeners(newNode);
            logVoiceCommand("SYSTEM", `Created Node: ${nodeName}`, "success");
        }
    });

    // Ellipsis Menu Placeholder
    const ellipsisBtn = document.querySelector('.header-btn i.fa-ellipsis')?.parentElement;
    ellipsisBtn?.addEventListener('click', () => {
        alert("Advanced Settings: \n- Offline Recognition: ON\n- AI Sensitivity: 85%\n- Remote Sync: ACTIVE");
    });
});