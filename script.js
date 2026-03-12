document.addEventListener('DOMContentLoaded', () => {
    console.log("PresentFlow Editor initialized.");

    // --- UI Button State & Functionalization ---
    let currentExtractedText = [];
    let currentPresentationId = null;
    let currentPreviewType = null;
    let currentPreviewUrl = null;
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

    // Present Button
    const presentBtn = document.querySelector('.primary-btn');
    presentBtn.addEventListener('click', () => {
        if (!document.fullscreenElement) {
            document.documentElement.requestFullscreen().catch(err => {
                alert(`Error attempting to enable full-screen mode: ${err.message}`);
            });
            logVoiceCommand("SYSTEM", "Presentation Mode Active", "success");
        } else {
            document.exitFullscreen();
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
            
            // In a real app, this would change the main viewport content
            if (tabName !== 'Slides') {
                document.querySelector('.flow-canvas').style.opacity = '0.5';
                setTimeout(() => {
                    alert(`${tabName} module is under construction. Showing placeholder.`);
                    document.querySelector('.nav-tab:first-child').click();
                    document.querySelector('.flow-canvas').style.opacity = '1';
                }, 500);
            }
        });
    });

    // --- PDF / PPTX Upload Logic ---
    const pdfUpload = document.getElementById('pdf-upload');
    const defaultStageContent = document.getElementById('default-stage-content');
    const pdfStageContent = document.getElementById('pdf-stage-content');
    const pdfFrame = document.getElementById('pdf-frame');
    const assetsListContainer = document.getElementById('assets-list-container');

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
                    
                    // Render the public URL in the iframe via Microsoft Office Viewer
                    const divider = currentPreviewUrl.includes('?') ? '&' : '?';
                    pdfFrame.src = currentPreviewUrl + divider + 'wdSlideIndex=1';
                    
                    loadingStageContent.style.display = 'none';
                    pdfStageContent.style.display = 'block';

                    const newAsset = document.createElement('div');
                    newAsset.className = 'asset-item';
                    newAsset.dataset.publicUrl = data.publicUrl;
                    newAsset.innerHTML = `
                        <div class="asset-card card-red">
                            <i class="fa-solid fa-file-powerpoint"></i>
                        </div>
                        <span class="asset-name" title="${file.name}">${file.name.length > 15 ? file.name.substring(0, 12) + '...' : file.name}</span>
                    `;
                    assetsListContainer.appendChild(newAsset);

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
        } else if (file) {
            alert("Format not supported for AI analysis. Please use .pdf or .pptx.");
        }
    });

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
            const divider = currentPreviewUrl.includes('?') ? '&' : '?';
            pdfFrame.src = currentPreviewUrl + divider + 'wdSlideIndex=' + pageNum;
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
            let finalTranscript = '';
            for (let i = event.resultIndex; i < event.results.length; ++i) {
                if (event.results[i].isFinal) finalTranscript += event.results[i][0].transcript;
            }
            if (finalTranscript) processCommand(finalTranscript);
        };

        recognition.onend = () => { if (isListening) recognition.start(); else updateMicUI(false); };
    }

    function processCommand(text) {
        const lowerText = text.trim().toLowerCase();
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
        }

        // 2. AI Keyword Search in extracted text
        if (currentExtractedText.length > 0) {
            let bestMatch = -1;
            for (let i = 0; i < currentExtractedText.length; i++) {
                const slideText = currentExtractedText[i].toLowerCase();
                // Split command into words and check if any unique long keywords match
                const keywords = lowerText.split(' ').filter(word => word.length > 4);
                if (keywords.some(kw => slideText.includes(kw))) {
                    bestMatch = i;
                    break;
                }
            }

            if (bestMatch !== -1) {
                const pageNum = bestMatch + 1;
                currentActiveSlide = pageNum;
                actionResult = `AI: Navigating to page ${pageNum}`;
                logVoiceCommand("USER", `"${text}"`, "success", actionResult);
                
                applySlideToFrame(pageNum);
                return; // Early return to avoid double logging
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
            const toolName = btn.querySelector('i').className.split('fa-')[1];
            logVoiceCommand("SYSTEM", `Tool Activated: ${toolName}`, "success");
        });
    });

    // Canvas Header Buttons
    const canvasBtns = document.querySelectorAll('.canvas-header .btn');
    canvasBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            const btnText = btn.textContent.trim();
            logVoiceCommand("SYSTEM", `Triggered: ${btnText}`, "success");
            if (btnText === 'Grid') {
                document.querySelector('.grid-background').style.opacity = 
                    document.querySelector('.grid-background').style.opacity === '0' ? '1' : '0';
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
    const graphNodes = document.querySelectorAll('.node');
    graphNodes.forEach(node => {
        node.addEventListener('click', () => {
            graphNodes.forEach(n => n.classList.remove('active'));
            node.classList.add('active');
            logVoiceCommand("SYSTEM", `Node Selected: ${node.textContent.trim()}`, "success");
        });
    });

    // Ellipsis Menu Placeholder
    const ellipsisBtn = document.querySelector('.header-btn i.fa-ellipsis')?.parentElement;
    ellipsisBtn?.addEventListener('click', () => {
        alert("Advanced Settings: \n- Offline Recognition: ON\n- AI Sensitivity: 85%\n- Remote Sync: ACTIVE");
    });
});