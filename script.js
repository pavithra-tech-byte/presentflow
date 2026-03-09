document.addEventListener('DOMContentLoaded', () => {
    console.log("PresentFlow Editor initialized.");

    // --- Node and Tab active states ---
    const nodes = document.querySelectorAll('.node');
    nodes.forEach(node => {
        node.addEventListener('click', () => {
            nodes.forEach(n => n.classList.remove('active'));
            node.classList.add('active');
        });
    });

    const tabs = document.querySelectorAll('.assets-tabs .tab');
    tabs.forEach(tab => {
        tab.addEventListener('click', () => {
            tabs.forEach(t => t.classList.remove('active'));
            tab.classList.add('active');
        });
    });

    // --- PDF Upload Logic ---
    const pdfUpload = document.getElementById('pdf-upload');
    const defaultStageContent = document.getElementById('default-stage-content');
    const pdfStageContent = document.getElementById('pdf-stage-content');
    const pdfFrame = document.getElementById('pdf-frame');
    const assetsListContainer = document.getElementById('assets-list-container');

    pdfUpload.addEventListener('change', async (event) => {
        const file = event.target.files[0];
        const loadingStageContent = document.getElementById('loading-stage-content');

        if (file && (file.type === 'application/pdf' || file.name.match(/\.pdf$/i))) {
            // Handle true PDF files in the iframe locally
            const fileURL = URL.createObjectURL(file);
            pdfFrame.src = fileURL;
            
            // Toggle view
            defaultStageContent.style.display = 'none';
            document.getElementById('office-stage-content').style.display = 'none';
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
            // 1. Show Loading State
            defaultStageContent.style.display = 'none';
            document.getElementById('office-stage-content').style.display = 'none';
            pdfStageContent.style.display = 'none';
            loadingStageContent.style.display = 'flex';

            const formData = new FormData();
            formData.append('presentation', file);

            try {
                // 2. Send file to the backend
                logVoiceCommand("SYSTEM", `Uploading ${file.name} to server...`, "loading");
                const response = await fetch('http://localhost:3000/api/upload', {
                    method: 'POST',
                    body: formData
                });

                const data = await response.json();

                if (response.ok && data.success) {
                    // 3. Render the public URL in the iframe
                    pdfFrame.src = data.viewerUrl;

                    // Toggle View to the iframe
                    loadingStageContent.style.display = 'none';
                    pdfStageContent.style.display = 'block';

                    let iconClass = 'fa-file-powerpoint';
                    
                    // Add to assets list
                    const newAsset = document.createElement('div');
                    newAsset.className = 'asset-item';
                    newAsset.innerHTML = `
                        <div class="asset-card card-red">
                            <i class="fa-solid ${iconClass}"></i>
                        </div>
                        <span class="asset-name" title="${file.name}">${file.name.length > 15 ? file.name.substring(0, 12) + '...' : file.name}</span>
                    `;
                    assetsListContainer.appendChild(newAsset);

                    logVoiceCommand("SYSTEM", `Uploaded Slides: ${file.name}`, "success");
                } else {
                    throw new Error(data.error || "Server upload failed.");
                }
            } catch (error) {
                console.error("Upload Error:", error);
                logVoiceCommand("SYSTEM", `Upload Failed: ${error.message}`, "error");
                alert(`Failed to upload presentation to server.\nError: ${error.message}\n\nPlease ensure you have started the backend server with 'node server.js'.`);
                
                // Revert UI to default presentation
                loadingStageContent.style.display = 'none';
                defaultStageContent.style.display = 'block';
            }
        } else if (file && file.name.match(/\.(doc|docx)$/i)) {
            // Handle Office Document Placeholder
            defaultStageContent.style.display = 'none';
            pdfStageContent.style.display = 'none';
            document.getElementById('office-stage-content').style.display = 'flex';

            let iconClass = 'fa-file-word';
            if (file.name.match(/\.(ppt|pptx)$/i)) iconClass = 'fa-file-powerpoint';

            document.getElementById('office-stage-icon').className = `fa-solid ${iconClass}`;
            document.getElementById('office-stage-title').textContent = file.name;

            // Reset mock presentation state
            currentOfficeSlide = 1;
            updateOfficeSlideUI();

            // Add to assets list
            const newAsset = document.createElement('div');
            newAsset.className = 'asset-item';
            newAsset.innerHTML = `
                <div class="asset-card card-red">
                    <i class="fa-solid ${iconClass}"></i>
                </div>
                <span class="asset-name" title="${file.name}">${file.name.length > 15 ? file.name.substring(0, 12) + '...' : file.name}</span>
            `;
            assetsListContainer.appendChild(newAsset);

            logVoiceCommand("SYSTEM", `Uploaded Document: ${file.name}`, "success");
        } else if (file) {
            alert("Please upload a valid presentation or document file (.pdf, .ppt, .pptx, .doc, .docx).");
        }
    });

    // --- Mock Presentation Logic --- //
    let currentOfficeSlide = 1;
    const totalOfficeSlides = 5;

    function updateOfficeSlideUI() {
        const titleContent = ['Introduction', 'Methodology', 'Data Analysis', 'Results', 'Conclusion'];
        document.getElementById('office-slide-indicator').textContent = `Slide ${currentOfficeSlide} / ${totalOfficeSlides}`;
        document.getElementById('office-slide-content').textContent = `Slide ${currentOfficeSlide}: ${titleContent[currentOfficeSlide - 1] || "Content"}`;
    }

    document.getElementById('office-prev-btn').addEventListener('click', () => {
        if (currentOfficeSlide > 1) {
            currentOfficeSlide--;
            updateOfficeSlideUI();
            logVoiceCommand("SYSTEM", `Navigated to slide ${currentOfficeSlide}`, "success");
        }
    });

    document.getElementById('office-next-btn').addEventListener('click', () => {
        if (currentOfficeSlide < totalOfficeSlides) {
            currentOfficeSlide++;
            updateOfficeSlideUI();
            logVoiceCommand("SYSTEM", `Navigated to slide ${currentOfficeSlide}`, "success");
        }
    });

    // --- Default Stage Presentation Logic ---
    let currentDefaultSlide = 2; // Starts at 02/06
    const totalDefaultSlides = 6;
    
    // Slide Data Definitions
    const defaultSlideData = [
        {
            title: 'Introduction',
            desc: 'Welcome to the Research Deck 2026. This presentation outlines our core findings and future growth trajectories based on recent data models.',
            showCharts: false
        },
        {
            title: 'Abstract',
            desc: 'Lorem ipsum dolor sit amet, consectetur adipiscing elit. Nullam tincidunt lacus sed gravida tincidunt. Vivamus tristique eros nec imperdiet aliquet.',
            showCharts: true
        },
        {
            title: 'Dataset Overview',
            desc: 'Our primary dataset consists of over 10,000 unique interaction points gathered continuously over the Q1/Q2 evaluation phase.',
            showCharts: false
        },
        {
            title: 'Live Demo',
            desc: 'Running real-time simulation of the interaction models. Notice the low latency response times across the distributed network.',
            showCharts: true
        },
        {
            title: 'Deep Analysis',
            desc: 'A comprehensive breakdown indicates a 42% improvement in overall efficiency compared to the previous fiscal year.',
            showCharts: true
        },
        {
            title: 'Conclusion',
            desc: 'The integrated approach has proven highly effective. We recommend proceeding with the phase 3 rollout immediately.',
            showCharts: false
        }
    ];

    function updateDefaultSlideUI() {
        const slideNumEl = document.querySelector('#default-stage-content .slide-num');
        const titleEl = document.querySelector('#default-stage-content .sc-title');
        const descEl = document.querySelector('#default-stage-content .sc-desc');
        const chartsEl = document.querySelector('#default-stage-content .sc-charts');
        
        const currentData = defaultSlideData[currentDefaultSlide - 1];

        if (slideNumEl) slideNumEl.textContent = `Slide 0${currentDefaultSlide} / 0${totalDefaultSlides}`;
        
        // Update full content dynamically
        if (titleEl) titleEl.textContent = currentData.title;
        if (descEl) descEl.textContent = currentData.desc;
        
        // Toggle charts visibility based on slide content
        if (chartsEl) {
            chartsEl.style.display = currentData.showCharts ? 'flex' : 'none';
        }
        
        const dots = document.querySelectorAll('#default-stage-content .dots-nav .dot');
        dots.forEach((d, i) => {
            if (i === currentDefaultSlide - 1) d.classList.add('active');
            else d.classList.remove('active');
        });
    }

    const defaultArrows = document.querySelectorAll('#default-stage-content .nav-arrows button');
    if (defaultArrows.length >= 2) {
        defaultArrows[0].addEventListener('click', () => {
             handlePrevSlide();
             logVoiceCommand("SYSTEM", "Navigated to previous slide", "success");
        });
        defaultArrows[1].addEventListener('click', () => {
             handleNextSlide();
             logVoiceCommand("SYSTEM", "Navigated to next slide", "success");
        });
    }

    function handleNextSlide() {
        const defaultStage = document.getElementById('default-stage-content');
        const officeStage = document.getElementById('office-stage-content');
        const pdfStage = document.getElementById('pdf-stage-content');

        if (defaultStage && defaultStage.style.display !== 'none') {
            if (currentDefaultSlide < totalDefaultSlides) {
                currentDefaultSlide++;
                updateDefaultSlideUI();
            }
            return "Navigated to next slide";
        } else if (officeStage && officeStage.style.display !== 'none') {
            document.getElementById('office-next-btn').click();
            return "Navigated to next slide";
        } else if (pdfStage && pdfStage.style.display !== 'none') {
            return "Please scroll PDF documents manually.";
        }
        return "No active presentation to navigate.";
    }

    function handlePrevSlide() {
        const defaultStage = document.getElementById('default-stage-content');
        const officeStage = document.getElementById('office-stage-content');
        const pdfStage = document.getElementById('pdf-stage-content');

        if (defaultStage && defaultStage.style.display !== 'none') {
            if (currentDefaultSlide > 1) {
                currentDefaultSlide--;
                updateDefaultSlideUI();
            }
            return "Navigated to previous slide";
        } else if (officeStage && officeStage.style.display !== 'none') {
            document.getElementById('office-prev-btn').click();
            return "Navigated to previous slide";
        } else if (pdfStage && pdfStage.style.display !== 'none') {
            return "Please scroll PDF documents manually.";
        }
        return "No active presentation to navigate.";
    }

    // --- Voice Recognition Logic ---
    const voiceBtns = [
        document.getElementById('toggle-voice-btn'),
        document.querySelector('.icon-btn.round') // Top nav mic button
    ].filter(Boolean);
    const voiceLogContainer = document.getElementById('voice-log-container');
    const voiceInputPlaceholder = document.querySelector('.voice-input-area input');

    let isListening = false;
    let recognition = null;

    function updateMicUI(active) {
        voiceBtns.forEach(btn => {
            btn.style.color = active ? 'var(--accent-red)' : '';
        });
        voiceInputPlaceholder.placeholder = active ? "Listening..." : "Listening for commands...";
    }

    // Check compatibility
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (SpeechRecognition) {
        recognition = new SpeechRecognition();
        recognition.continuous = true;
        recognition.interimResults = true;
        recognition.lang = 'en-US';

        let currentVoiceItem = null;

        recognition.onstart = () => {
            isListening = true;
            updateMicUI(true);
            logVoiceCommand("SYSTEM", "Microphone Active", "success");
        };

        recognition.onresult = (event) => {
            let interimTranscript = '';
            let finalTranscript = '';

            for (let i = event.resultIndex; i < event.results.length; ++i) {
                if (event.results[i].isFinal) {
                    finalTranscript += event.results[i][0].transcript;
                } else {
                    interimTranscript += event.results[i][0].transcript;
                }
            }

            if (interimTranscript && !currentVoiceItem) {
                // Create a temporary "listening" item
                currentVoiceItem = createLogItem("NOW", interimTranscript, "loading", "Listening...");
                voiceLogContainer.insertBefore(currentVoiceItem, voiceLogContainer.firstChild);
            } else if (interimTranscript && currentVoiceItem) {
                // Update temporary item
                currentVoiceItem.querySelector('.vi-command').textContent = `"${interimTranscript}"`;
            }

            if (finalTranscript) {
                if (currentVoiceItem) {
                    currentVoiceItem.remove(); // Remove interim
                    currentVoiceItem = null;
                }

                processCommand(finalTranscript);
            }
        };

        function processCommand(text) {
            const lowerText = text.trim().toLowerCase();
            let actionResult = "No action triggered";
            let status = "success";

            // Basic Commands
            if (lowerText.includes('abstract')) {
                actionResult = "Selected Abstract node";
                selectNodeByText('Abstract');
            } else if (lowerText.includes('dataset')) {
                actionResult = "Selected Dataset node";
                selectNodeByText('Dataset');
            } else if (lowerText.includes('demo')) {
                actionResult = "Selected Demo node";
                selectNodeByText('Demo');
            } else if (lowerText.includes('results')) {
                actionResult = "Selected Results node";
                selectNodeByText('Results');
            } else if (lowerText.includes('upload') || lowerText.includes('presentation')) {
                pdfUpload.click();
                actionResult = "Opened file picker";
            } else if (lowerText.includes('next slide')) {
                actionResult = handleNextSlide();
            } else if (lowerText.includes('previous slide')) {
                actionResult = handlePrevSlide();
            } else if (lowerText.includes('go to slide')) {
                // Extract number from string like "go to slide 3" or "go to slide number 3"
                const match = lowerText.match(/\b(\d+)\b/);
                if (match) {
                    const targetSlide = parseInt(match[1]);
                    if (targetSlide >= 1 && targetSlide <= totalOfficeSlides) {
                        currentOfficeSlide = targetSlide;
                        updateOfficeSlideUI();
                        actionResult = `Jumped to slide ${targetSlide}`;
                    } else {
                        actionResult = `Slide ${targetSlide} out of range`;
                        status = "error";
                    }
                } else {
                    actionResult = "Could not parse slide number";
                    status = "error";
                }
            }

            // Append final item
            const finalItem = createLogItem(new Date().toLocaleTimeString([], { minute: '2-digit', second: '2-digit' }), `"${text.trim()}"`, status, actionResult);
            voiceLogContainer.insertBefore(finalItem, voiceLogContainer.firstChild);

            // Generate Voice Output (Text-To-Speech)
            if ('speechSynthesis' in window) {
                window.speechSynthesis.cancel(); // Stop current speech
                const utterance = new SpeechSynthesisUtterance(actionResult);
                utterance.rate = 1.1; // Slightly faster natural voice
                window.speechSynthesis.speak(utterance);
            }

            // Keep history trimmed
            if (voiceLogContainer.children.length > 5) {
                voiceLogContainer.lastChild.remove();
            }
        }

        // --- Tie Text Input to the Command Processor ---
        const sendBtn = document.querySelector('.send-btn');
        const textInput = document.querySelector('.voice-input-area input');

        function handleTextInput() {
            if (textInput.value.trim() !== '') {
                processCommand(textInput.value);
                textInput.value = '';
            }
        }

        sendBtn.addEventListener('click', handleTextInput);
        textInput.addEventListener('keypress', (e) => {
            if (e.key === 'Enter') handleTextInput();
        });

        recognition.onerror = (event) => {
            console.error('Speech recognition error', event.error);
            logVoiceCommand("ERROR", event.error, "error");
            isListening = false;
            updateMicUI(false);
        };

        recognition.onend = () => {
            if (isListening) {
                // Auto restart if it wasn't manually stopped
                try { recognition.start(); } catch (e) { }
            } else {
                updateMicUI(false);
                logVoiceCommand("SYSTEM", "Microphone Off", "");
            }
        };
    } else {
        voiceBtns.forEach(btn => {
            btn.style.opacity = '0.5';
            btn.title = 'Voice recognition not supported in this browser';
        });
        logVoiceCommand("SYSTEM", "Browser not supported", "error");
    }

    voiceBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            if (!recognition) return;

            if (isListening) {
                isListening = false;
                recognition.stop();
            } else {
                try {
                    if (window.location.protocol === 'file:') {
                        alert(`Browsers physically disable the microphone for local files (C:/). \n\nWe've enabled a Text Input Fallback. You can test your voice commands by typing them in the text box at the bottom right!`);
                        document.querySelector('.voice-input-area input').focus();
                        return;
                    }

                    // Try to start recognition regardless of protocol
                    // (Chrome blocks it on file://, but Safari/Edge sometimes allow it or require specific flags)
                    recognition.start();
                } catch (e) {
                    console.error("Could not start recognition:", e);
                    alert(`Could not start microphone. Error: ${e.message}`);
                }
            }
        });
    });

    // Helper to log non-voice events visually
    function logVoiceCommand(time, command, resultType, resultText = "") {
        const item = createLogItem(time, command, resultType, resultText);
        voiceLogContainer.insertBefore(item, voiceLogContainer.firstChild);
        if (voiceLogContainer.children.length > 5) {
            voiceLogContainer.lastChild.remove();
        }
    }

    // Helper to create log HTML
    function createLogItem(time, command, type, resultText) {
        const div = document.createElement('div');
        div.className = `voice-item ${type === 'loading' ? 'current' : 'past'}`;

        let iconHtml = '';
        if (type === 'success') iconHtml = '<i class="fa-solid fa-check" style="color: var(--accent-green)"></i>';
        else if (type === 'error') iconHtml = '<i class="fa-solid fa-xmark" style="color: var(--accent-red)"></i>';
        else if (type === 'loading') iconHtml = '<div class="loader-dot"></div>';

        div.innerHTML = `
            <div class="vi-icon ${type === 'loading' ? 'active' : ''}"><i class="fa-solid fa-microphone"></i></div>
            <div class="vi-content">
                <div class="vi-time">${time === 'SYSTEM' ? 'SYSTEM' : 'VOICE - ' + time}</div>
                <div class="vi-command">${command}</div>
                ${resultText || type ? `<div class="vi-result ${type}">${iconHtml} ${resultText}</div>` : ''}
            </div>
        `;
        return div;
    }

    // Helper to select nodes
    function selectNodeByText(text) {
        nodes.forEach(n => {
            if (n.textContent.includes(text)) {
                nodes.forEach(node => node.classList.remove('active'));
                n.classList.add('active');
            }
        });
    }
});
