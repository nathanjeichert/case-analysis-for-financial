document.addEventListener('DOMContentLoaded', () => {
    // Tab switching logic
    window.openTab = (tabName) => {
        document.querySelectorAll('.tab-content').forEach(tab => tab.classList.remove('active'));
        document.querySelectorAll('.tab-button').forEach(button => button.classList.remove('active'));
        document.getElementById(tabName).classList.add('active');
        document.querySelector(`.tab-button[onclick="openTab('${tabName}')"]`).classList.add('active');
    };

    // Home Tab Logic
    const folderPicker = document.getElementById('folder-picker');
    const ingestFilesBtn = document.getElementById('ingest-files');
    const runAnalysisBtn = document.getElementById('run-analysis');
    const clearCacheBtn = document.getElementById('clear-cache');
    const countTokensBtn = document.getElementById('count-tokens');
    
    // Analyze Full Files Tab Logic
    const folderPickerFull = document.getElementById('folder-picker-full');
    const ingestFilesFullBtn = document.getElementById('ingest-files-full');
    const loadFileTreeBtn = document.getElementById('load-file-tree');
    const fileSelectionContainer = document.getElementById('file-selection-container');
    const fileTree = document.getElementById('file-tree');
    const selectedTokenCount = document.getElementById('selected-token-count');
    const tokenProgress = document.getElementById('token-progress');
    const runFullAnalysisBtn = document.getElementById('run-full-analysis');
    const selectAllFilesBtn = document.getElementById('select-all-files');
    const clearSelectionBtn = document.getElementById('clear-selection');
    const progressContainer = document.getElementById('progress-container');
    const progressBar = document.getElementById('progress-bar');
    const progressText = document.getElementById('progress-text');
    const resultsContainer = document.getElementById('results-container');
    const excelPreview = document.getElementById('excel-preview');
    const tokenCountContainer = document.getElementById('token-count-container');
    const tokenCountDisplay = document.getElementById('token-count-display');

    // Ingest Files button handler
    ingestFilesBtn.addEventListener('click', async () => {
        if (!folderPicker.files.length) {
            alert('Please select a client folder.');
            return;
        }

        // Disable button during ingestion
        ingestFilesBtn.disabled = true;
        ingestFilesBtn.textContent = 'Ingesting Files...';

        progressContainer.classList.remove('hidden');
        resultsContainer.classList.add('hidden');
        progressBar.style.width = '0%';
        progressText.textContent = 'Starting file ingestion...';

        const folderPath = folderPicker.files[0].webkitRelativePath.split('/')[0];
        
        try {
            const response = await fetch('/ingest-files', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ folder_path: folderPath })
            });

            if (response.ok) {
                const reader = response.body.getReader();
                const decoder = new TextDecoder();
                let buffer = '';

                while (true) {
                    const { value, done } = await reader.read();
                    if (done) break;
                    
                    buffer += decoder.decode(value, { stream: true });
                    const lines = buffer.split('\n');
                    buffer = lines.pop();
                    
                    for (const line of lines) {
                        if (line.trim().startsWith('data: ')) {
                            try {
                                const jsonStr = line.replace('data: ', '');
                                const data = JSON.parse(jsonStr);
                                if (data.progress !== undefined) {
                                    progressBar.style.width = `${data.progress}%`;
                                    progressText.textContent = data.status;
                                }
                                if (data.result) {
                                    progressText.textContent = data.result;
                                    // Enable the analysis button after ingestion
                                    runAnalysisBtn.disabled = false;
                                }
                                if (data.error) {
                                    progressText.textContent = `Error: ${data.error}`;
                                }
                            } catch (e) {
                                console.error('Error parsing stream:', e, 'Line:', line);
                            }
                        }
                    }
                }
            } else {
                alert('File ingestion failed. Check the console for details.');
            }
        } finally {
            ingestFilesBtn.disabled = false;
            ingestFilesBtn.textContent = 'Ingest Files (OCR/Extract Text)';
        }
    });

    runAnalysisBtn.addEventListener('click', async () => {
        if (!folderPicker.files.length) {
            alert('Please select a client folder.');
            return;
        }

        // Disable button during analysis to prevent multiple submissions
        runAnalysisBtn.disabled = true;
        runAnalysisBtn.textContent = 'Analysis Running...';

        progressContainer.classList.remove('hidden');
        resultsContainer.classList.add('hidden');
        progressBar.style.width = '0%';
        progressText.textContent = 'Starting analysis...';

        // Get folder name from the browser's directory picker
        const folderPath = folderPicker.files[0].webkitRelativePath.split('/')[0];
        console.log('Selected folder path:', folderPath);
        console.log('Files selected:', folderPicker.files.length);
        
        try {
            const response = await fetch('/run-analysis', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ folder_path: folderPath })
            });

            if (response.ok) {
                const reader = response.body.getReader();
                const decoder = new TextDecoder();
                let buffer = '';

                while (true) {
                    const { value, done } = await reader.read();
                    if (done) break;
                    
                    buffer += decoder.decode(value, { stream: true });
                    const lines = buffer.split('\n');
                    buffer = lines.pop(); // Keep incomplete line in buffer
                    
                    for (const line of lines) {
                        if (line.trim().startsWith('data: ')) {
                            try {
                                const jsonStr = line.replace('data: ', '');
                                const data = JSON.parse(jsonStr);
                                if (data.progress !== undefined) {
                                    progressBar.style.width = `${data.progress}%`;
                                    progressText.textContent = data.status;
                                }
                                if (data.result) {
                                    excelPreview.innerHTML = data.result;
                                    resultsContainer.classList.remove('hidden');
                                }
                            } catch (e) {
                                console.error('Error parsing stream:', e, 'Line:', line);
                            }
                        }
                    }
                }
            } else {
                alert('Analysis failed. Check the console for details.');
            }
        } finally {
            // Re-enable button after analysis completes (success or failure)
            runAnalysisBtn.disabled = false;
            runAnalysisBtn.textContent = 'Run Analysis';
        }
    });

    clearCacheBtn.addEventListener('click', async () => {
        if (!folderPicker.files.length) {
            alert('Please select a client folder first.');
            return;
        }

        const folderPath = folderPicker.files[0].webkitRelativePath.split('/')[0];
        
        if (confirm(`Clear cache and force re-extraction for "${folderPath}"?`)) {
            try {
                clearCacheBtn.disabled = true;
                clearCacheBtn.textContent = 'Clearing Cache...';
                
                const response = await fetch('/clear-cache', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ folder_path: folderPath })
                });

                const result = await response.json();
                if (response.ok) {
                    alert(`✅ ${result.message}`);
                } else {
                    alert(`❌ Error: ${result.error}`);
                }
            } catch (error) {
                alert(`❌ Error clearing cache: ${error.message}`);
            } finally {
                clearCacheBtn.disabled = false;
                clearCacheBtn.textContent = 'Clear Cache & Re-extract';
            }
        }
    });

    countTokensBtn.addEventListener('click', async () => {
        if (!folderPicker.files.length) {
            alert('Please select a client folder first.');
            return;
        }

        const folderPath = folderPicker.files[0].webkitRelativePath.split('/')[0];
        
        try {
            countTokensBtn.disabled = true;
            countTokensBtn.textContent = 'Counting Tokens...';
            
            const response = await fetch('/count-tokens', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ folder_path: folderPath })
            });

            if (response.ok) {
                const result = await response.json();
                
                // Display the token count results
                tokenCountDisplay.innerHTML = `
                    <div class="token-results">
                        <h4>Token Count for "${folderPath}"</h4>
                        <div class="token-stats">
                            <p><strong>Total Tokens:</strong> ${result.total_tokens.toLocaleString()}</p>
                            <p><strong>Total Characters:</strong> ${result.total_characters.toLocaleString()}</p>
                            <p><strong>Files Processed:</strong> ${result.file_count}</p>
                            <p><strong>Model:</strong> ${result.model}</p>
                        </div>
                        <div class="cost-estimate">
                            <p><strong>Estimated Cost (Input):</strong> $${result.estimated_cost.toFixed(4)}</p>
                            <p class="note">*Based on current OpenAI pricing for ${result.model}</p>
                        </div>
                    </div>
                `;
                tokenCountContainer.classList.remove('hidden');
            } else {
                const error = await response.json();
                alert(`Token counting failed: ${error.error}`);
            }
        } catch (error) {
            console.error('Token counting error:', error);
            alert('Token counting failed. Check the console for details.');
        } finally {
            countTokensBtn.disabled = false;
            countTokensBtn.textContent = 'Count Tokens';
        }
    });

    // Analyze Full Files Tab Logic
    let selectedFiles = new Set();
    let fileTokenCounts = new Map();

    // Ingest Files for Full Analysis tab
    ingestFilesFullBtn.addEventListener('click', async () => {
        if (!folderPickerFull.files.length) {
            alert('Please select a client folder.');
            return;
        }

        const folderPath = folderPickerFull.files[0].webkitRelativePath.split('/')[0];
        
        // Use the same ingest logic as the home tab
        ingestFilesFullBtn.disabled = true;
        ingestFilesFullBtn.textContent = 'Ingesting Files...';

        const progressContainerFull = document.getElementById('progress-container-full');
        const progressBarFull = document.getElementById('progress-bar-full');
        const progressTextFull = document.getElementById('progress-text-full');

        progressContainerFull.classList.remove('hidden');
        progressBarFull.style.width = '0%';
        progressTextFull.textContent = 'Starting file ingestion...';
        
        try {
            const response = await fetch('/ingest-files', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ folder_path: folderPath })
            });

            if (response.ok) {
                const reader = response.body.getReader();
                const decoder = new TextDecoder();
                let buffer = '';

                while (true) {
                    const { value, done } = await reader.read();
                    if (done) break;
                    
                    buffer += decoder.decode(value, { stream: true });
                    const lines = buffer.split('\n');
                    buffer = lines.pop();
                    
                    for (const line of lines) {
                        if (line.trim().startsWith('data: ')) {
                            try {
                                const jsonStr = line.replace('data: ', '');
                                const data = JSON.parse(jsonStr);
                                if (data.progress !== undefined) {
                                    progressBarFull.style.width = `${data.progress}%`;
                                    progressTextFull.textContent = data.status;
                                }
                                if (data.result) {
                                    progressTextFull.textContent = data.result;
                                    // Enable the load file tree button after ingestion
                                    loadFileTreeBtn.disabled = false;
                                }
                                if (data.error) {
                                    progressTextFull.textContent = `Error: ${data.error}`;
                                }
                            } catch (e) {
                                console.error('Error parsing stream:', e, 'Line:', line);
                            }
                        }
                    }
                }
            } else {
                alert('File ingestion failed. Check the console for details.');
            }
        } finally {
            ingestFilesFullBtn.disabled = false;
            ingestFilesFullBtn.textContent = 'Ingest Files (OCR/Extract Text)';
        }
    });

    // Load File Tree button
    loadFileTreeBtn.addEventListener('click', async () => {
        if (!folderPickerFull.files.length) {
            alert('Please select a client folder first.');
            return;
        }

        const folderPath = folderPickerFull.files[0].webkitRelativePath.split('/')[0];
        
        try {
            loadFileTreeBtn.disabled = true;
            loadFileTreeBtn.textContent = 'Loading Files...';
            
            const response = await fetch('/get-file-tree', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ folder_path: folderPath })
            });

            if (response.ok) {
                const result = await response.json();
                displayFileTree(result.files);
                fileSelectionContainer.classList.remove('hidden');
            } else {
                const error = await response.json();
                alert(`Failed to load files: ${error.error}`);
            }
        } catch (error) {
            console.error('File tree loading error:', error);
            alert('Failed to load file tree. Check the console for details.');
        } finally {
            loadFileTreeBtn.disabled = false;
            loadFileTreeBtn.textContent = 'Load File Selection';
        }
    });

    function displayFileTree(files) {
        fileTree.innerHTML = '';
        fileTokenCounts.clear();
        selectedFiles.clear();
        
        if (files.length === 0) {
            fileTree.innerHTML = '<p>No files found. Please run file ingestion first.</p>';
            return;
        }

        files.forEach(file => {
            fileTokenCounts.set(file.name, file.tokens);
            
            const fileItem = document.createElement('div');
            fileItem.className = 'file-item';
            fileItem.innerHTML = `
                <input type="checkbox" class="file-checkbox" data-file="${file.name}">
                <span class="file-icon">📄</span>
                <span class="file-name">${file.name}</span>
                <span class="file-tokens">${file.tokens.toLocaleString()} tokens</span>
            `;
            
            const checkbox = fileItem.querySelector('.file-checkbox');
            checkbox.addEventListener('change', () => updateSelection());
            
            fileTree.appendChild(fileItem);
        });
        
        updateTokenDisplay();
    }

    function updateSelection() {
        selectedFiles.clear();
        
        document.querySelectorAll('.file-checkbox:checked').forEach(checkbox => {
            selectedFiles.add(checkbox.dataset.file);
        });
        
        updateTokenDisplay();
    }

    function updateTokenDisplay() {
        let totalTokens = 0;
        selectedFiles.forEach(fileName => {
            totalTokens += fileTokenCounts.get(fileName) || 0;
        });
        
        selectedTokenCount.textContent = totalTokens.toLocaleString();
        
        // Update progress bar
        const percentage = Math.min((totalTokens / 950000) * 100, 100);
        tokenProgress.style.width = `${percentage}%`;
        
        // Enable/disable analysis button based on selection and limit
        runFullAnalysisBtn.disabled = totalTokens === 0 || totalTokens > 950000;
        
        // Change color based on limit
        if (totalTokens > 950000) {
            tokenProgress.style.background = '#dc3545';
            selectedTokenCount.style.color = '#dc3545';
        } else if (totalTokens > 750000) {
            tokenProgress.style.background = '#ffc107';
            selectedTokenCount.style.color = '#856404';
        } else {
            tokenProgress.style.background = '#28a745';
            selectedTokenCount.style.color = '#155724';
        }
    }

    // Select All button
    selectAllFilesBtn.addEventListener('click', () => {
        // Check if selecting all would exceed limit
        let totalTokens = 0;
        fileTokenCounts.forEach(tokens => totalTokens += tokens);
        
        if (totalTokens > 950000) {
            alert('Cannot select all files - would exceed 950,000 token limit.');
            return;
        }
        
        document.querySelectorAll('.file-checkbox').forEach(checkbox => {
            checkbox.checked = true;
        });
        updateSelection();
    });

    // Clear Selection button
    clearSelectionBtn.addEventListener('click', () => {
        document.querySelectorAll('.file-checkbox').forEach(checkbox => {
            checkbox.checked = false;
        });
        updateSelection();
    });

    // Run Full Analysis button
    runFullAnalysisBtn.addEventListener('click', async () => {
        if (!folderPickerFull.files.length) {
            alert('Please select a client folder first.');
            return;
        }

        if (selectedFiles.size === 0) {
            alert('Please select files to analyze.');
            return;
        }

        const folderPath = folderPickerFull.files[0].webkitRelativePath.split('/')[0];
        const selectedFilesList = Array.from(selectedFiles);
        
        // Disable button during analysis
        runFullAnalysisBtn.disabled = true;
        runFullAnalysisBtn.textContent = 'Running Analysis...';

        // Show progress
        const progressContainerFull = document.getElementById('progress-container-full');
        const progressBarFull = document.getElementById('progress-bar-full');
        const progressTextFull = document.getElementById('progress-text-full');
        const resultsContainerFull = document.getElementById('results-container-full');
        const excelPreviewFull = document.getElementById('excel-preview-full');

        progressContainerFull.classList.remove('hidden');
        resultsContainerFull.classList.add('hidden');
        progressBarFull.style.width = '0%';
        progressTextFull.textContent = 'Starting full files analysis...';
        
        try {
            const response = await fetch('/analyze-full-files', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ 
                    folder_path: folderPath,
                    selected_files: selectedFilesList
                })
            });

            if (response.ok) {
                const reader = response.body.getReader();
                const decoder = new TextDecoder();
                let buffer = '';

                while (true) {
                    const { value, done } = await reader.read();
                    if (done) break;
                    
                    buffer += decoder.decode(value, { stream: true });
                    const lines = buffer.split('\n');
                    buffer = lines.pop();
                    
                    for (const line of lines) {
                        if (line.trim().startsWith('data: ')) {
                            try {
                                const jsonStr = line.replace('data: ', '');
                                const data = JSON.parse(jsonStr);
                                if (data.progress !== undefined) {
                                    progressBarFull.style.width = `${data.progress}%`;
                                    progressTextFull.textContent = data.status;
                                }
                                if (data.result) {
                                    excelPreviewFull.innerHTML = data.result;
                                    resultsContainerFull.classList.remove('hidden');
                                }
                                if (data.error) {
                                    progressTextFull.textContent = `Error: ${data.error}`;
                                    progressTextFull.style.color = '#dc3545';
                                }
                            } catch (e) {
                                console.error('Error parsing stream:', e, 'Line:', line);
                            }
                        }
                    }
                }
            } else {
                alert('Full files analysis failed. Check the console for details.');
            }
        } catch (error) {
            console.error('Full files analysis error:', error);
            alert('Analysis failed. Check the console for details.');
        } finally {
            runFullAnalysisBtn.disabled = false;
            runFullAnalysisBtn.textContent = 'Run AI Analysis';
        }
    });

    // Search Parameters Tab Logic
    const questionsContainer = document.getElementById('questions-container');
    const addQuestionBtn = document.getElementById('add-question');
    const saveParametersBtn = document.getElementById('save-parameters');

    const loadParameters = async () => {
        const response = await fetch('/get-parameters');
        const params = await response.json();
        renderParameters(params.questions);
    };

    const renderParameters = (questions) => {
        questionsContainer.innerHTML = '';
        questions.forEach((q, index) => {
            const questionEl = document.createElement('div');
            questionEl.className = 'question';
            questionEl.innerHTML = `
                <div class="question-header">
                    <strong>Question ${index + 1}</strong>
                    <button class="delete-question" data-index="${index}">Delete</button>
                </div>
                <div class="form-group">
                    <label>Question:</label>
                    <input type="text" class="question-text" value="${q.question}">
                </div>
                <div class="form-group">
                    <label>Description:</label>
                    <input type="text" class="question-description" value="${q.description}">
                </div>
                <div class="form-group">
                    <label>Type:</label>
                    <select class="question-type">
                        <option value="open_ended" ${q.type === 'open_ended' ? 'selected' : ''}>Open-ended</option>
                        <option value="boolean" ${q.type === 'boolean' ? 'selected' : ''}>Yes/No</option>
                        <option value="dropdown" ${q.type === 'dropdown' ? 'selected' : ''}>Dropdown</option>
                    </select>
                </div>
                <div class="dropdown-options ${q.type !== 'dropdown' ? 'hidden' : ''}">
                    <label>Dropdown Options:</label>
                    ${(q.options || []).map((opt, i) => `
                        <div class="dropdown-option">
                            <input type="text" value="${opt}">
                            <button class="delete-option" data-q-index="${index}" data-o-index="${i}">x</button>
                        </div>
                    `).join('')}
                    <button class="add-option" data-index="${index}">Add Option</button>
                </div>
            `;
            questionsContainer.appendChild(questionEl);
        });
    };

    addQuestionBtn.addEventListener('click', () => {
        const newQuestion = { id: `q_${Date.now()}`, question: '', description: '', type: 'open_ended' };
        const currentParams = getParamsFromUI();
        currentParams.push(newQuestion);
        renderParameters(currentParams);
    });

    saveParametersBtn.addEventListener('click', async () => {
        const questions = getParamsFromUI();
        await fetch('/save-parameters', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ questions })
        });
        alert('Parameters saved!');
    });

    questionsContainer.addEventListener('click', (e) => {
        if (e.target.classList.contains('delete-question')) {
            const index = e.target.dataset.index;
            const currentParams = getParamsFromUI();
            currentParams.splice(index, 1);
            renderParameters(currentParams);
        }
        if (e.target.classList.contains('add-option')) {
            const index = e.target.dataset.index;
            const currentParams = getParamsFromUI();
            if (!currentParams[index].options) currentParams[index].options = [];
            currentParams[index].options.push('');
            renderParameters(currentParams);
        }
        if (e.target.classList.contains('delete-option')) {
            const { qIndex, oIndex } = e.target.dataset;
            const currentParams = getParamsFromUI();
            currentParams[qIndex].options.splice(oIndex, 1);
            renderParameters(currentParams);
        }
    });

    questionsContainer.addEventListener('change', (e) => {
        if (e.target.classList.contains('question-type')) {
            const optionsDiv = e.target.closest('.question').querySelector('.dropdown-options');
            if (e.target.value === 'dropdown') {
                optionsDiv.classList.remove('hidden');
            } else {
                optionsDiv.classList.add('hidden');
            }
        }
    });

    const getParamsFromUI = () => {
        const questions = [];
        document.querySelectorAll('.question').forEach(qEl => {
            const question = qEl.querySelector('.question-text').value;
            const description = qEl.querySelector('.question-description').value;
            const type = qEl.querySelector('.question-type').value;
            const options = type === 'dropdown'
                ? [...qEl.querySelectorAll('.dropdown-option input')].map(input => input.value)
                : [];
            questions.push({ id: `q_${Date.now()}`, question, description, type, options });
        });
        return questions;
    };

    // Settings Tab Logic
    const apiKeyInput = document.getElementById('api-key');
    const saveApiKeyBtn = document.getElementById('save-api-key');
    const folderSelectionContainer = document.getElementById('folder-selection-container');
    const selectAllFoldersBtn = document.getElementById('select-all-folders');
    const deselectAllFoldersBtn = document.getElementById('deselect-all-folders');
    const saveFolderConfigBtn = document.getElementById('save-folder-config');

    const loadApiKey = async () => {
        const response = await fetch('/get-api-key');
        const data = await response.json();
        if (data.api_key) {
            apiKeyInput.value = data.api_key;
        }
    };

    saveApiKeyBtn.addEventListener('click', async () => {
        const apiKey = apiKeyInput.value;
        await fetch('/save-api-key', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ api_key: apiKey })
        });
        alert('API Key saved!');
    });

    const loadFolderConfig = async () => {
        const response = await fetch('/get-folder-config');
        const config = await response.json();
        renderFolderSelection(config.all_folders, config.selected_folders);
    };

    const renderFolderSelection = (allFolders, selectedFolders) => {
        folderSelectionContainer.innerHTML = '';
        allFolders.forEach(folder => {
            const checkbox = document.createElement('div');
            checkbox.className = 'checkbox-group';
            checkbox.innerHTML = `
                <input type="checkbox" id="folder-${folder}" value="${folder}" ${selectedFolders.includes(folder) ? 'checked' : ''}>
                <label for="folder-${folder}">${folder}</label>
            `;
            folderSelectionContainer.appendChild(checkbox);
        });
    };

    selectAllFoldersBtn.addEventListener('click', () => {
        folderSelectionContainer.querySelectorAll('input[type="checkbox"]').forEach(cb => cb.checked = true);
    });

    deselectAllFoldersBtn.addEventListener('click', () => {
        folderSelectionContainer.querySelectorAll('input[type="checkbox"]').forEach(cb => cb.checked = false);
    });

    saveFolderConfigBtn.addEventListener('click', async () => {
        const selected_folders = [...folderSelectionContainer.querySelectorAll('input:checked')].map(cb => cb.value);
        await fetch('/save-folder-config', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ selected_folders })
        });
        alert('Folder selection saved!');
    });

    // Critical Documents Logic
    const criticalDocsContainer = document.getElementById('critical-docs-container');
    const addKeywordBtn = document.getElementById('add-keyword');
    const saveCriticalDocsBtn = document.getElementById('save-critical-docs');

    const loadCriticalDocsConfig = async () => {
        const response = await fetch('/get-critical-docs-config');
        const config = await response.json();
        renderCriticalDocsConfig(config.keywords);
    };

    const renderCriticalDocsConfig = (keywords) => {
        criticalDocsContainer.innerHTML = '';
        keywords.forEach((keyword, index) => {
            const keywordDiv = document.createElement('div');
            keywordDiv.className = 'keyword-config';
            keywordDiv.innerHTML = `
                <div style="display: flex; gap: 10px; align-items: center; margin-bottom: 10px;">
                    <input type="text" value="${keyword.term}" placeholder="Keyword" style="flex: 1;">
                    <select style="width: 120px;">
                        <option value="contains" ${keyword.match_type === 'contains' ? 'selected' : ''}>Contains</option>
                        <option value="exact" ${keyword.match_type === 'exact' ? 'selected' : ''}>Is Exactly</option>
                    </select>
                    <button class="btn btn-secondary delete-keyword" data-index="${index}">Delete</button>
                </div>
            `;
            criticalDocsContainer.appendChild(keywordDiv);
        });
    };

    addKeywordBtn.addEventListener('click', () => {
        const currentKeywords = getCriticalDocsFromUI();
        currentKeywords.push({ term: '', match_type: 'contains' });
        renderCriticalDocsConfig(currentKeywords);
    });

    criticalDocsContainer.addEventListener('click', (e) => {
        if (e.target.classList.contains('delete-keyword')) {
            const index = e.target.dataset.index;
            const currentKeywords = getCriticalDocsFromUI();
            currentKeywords.splice(index, 1);
            renderCriticalDocsConfig(currentKeywords);
        }
    });

    const getCriticalDocsFromUI = () => {
        const keywords = [];
        criticalDocsContainer.querySelectorAll('.keyword-config').forEach(keywordEl => {
            const term = keywordEl.querySelector('input').value;
            const match_type = keywordEl.querySelector('select').value;
            if (term.trim()) {
                keywords.push({ term: term.trim(), match_type });
            }
        });
        return keywords;
    };

    saveCriticalDocsBtn.addEventListener('click', async () => {
        const keywords = getCriticalDocsFromUI();
        await fetch('/save-critical-docs-config', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ keywords })
        });
        alert('Critical documents configuration saved!');
    });

    // Initial loads
    loadParameters();
    loadApiKey();
    loadFolderConfig();
    loadCriticalDocsConfig();
});
