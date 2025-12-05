document.addEventListener('DOMContentLoaded', () => {
    // --- DOM Elements (All declared upfront) ---
    const excelImporter = document.getElementById('excel-importer');
    const clearStorageBtn = document.getElementById('clear-storage-btn');
    const courseNavContainer = document.querySelector('.course-nav-container');
    const userDisplay = document.getElementById('current-user-display');
    const userDropdownBtn = document.getElementById('user-dropdown-btn');
    const userList = document.getElementById('user-list');
    const mainContent = document.querySelector('.main-content'); 
    const courseTitle = document.getElementById('course-title');
    const courseInstructor = document.getElementById('course-instructor');
    const videoPlayer = document.querySelector(".video-container-main video");
    const transcriptContent = document.querySelector(".transcript-content-main");
    const middlePanelNav = document.querySelector('.middle-panel-nav');
    const currentThemeTitle = document.getElementById('current-theme-title');
    const aiTabsContainer = document.querySelector('.ai-tabs-container');
    const aiContentDisplay = document.querySelector('.ai-content-display p');
    const modelSelectionRadios = document.getElementById('model-selection-radios');
    const commentTextarea = document.getElementById('evaluation-comment');
    const saveSectionButton = document.getElementById('btn-save-section');
    const exportExcelButton = document.getElementById('btn-export-excel');
    const saveAndNextThemeButton = document.getElementById('btn-save-and-next-theme');

    // --- Global State & Data ---
    const USERS = ['tang', 'yujia', 'zy'];
    let COURSES = [];
    const THEMES = ['内容简介', '术语说明', '课程大纲', '内容要点', '标签', '课程特色', '学习收益', '机会策演'];
    const AI_MODELS = ['混元', 'DeepSeek', '千问', 'Gemini2.5', 'GPT5'];
    
    let allData = {}; 
    let externalData = []; 
    let currentUser = 'tang';
    let currentCourseIndex = 0;
    let currentThemeIndex = 0;
    
    // --- LocalStorage Keys ---
    const STORAGE_KEYS = {
        COURSES: 'evaluation_courses',
        EXTERNAL_DATA: 'evaluation_external_data',
        ALL_DATA: 'evaluation_all_data',
        CURRENT_USER: 'evaluation_current_user',
        CURRENT_COURSE_INDEX: 'evaluation_current_course_index',
        CURRENT_THEME_INDEX: 'evaluation_current_theme_index',
        TIMESTAMP: 'evaluation_timestamp'
    };

    // --- LocalStorage Functions ---
    
    // 保存所有数据到本地存储
    function saveToLocalStorage() {
        try {
            localStorage.setItem(STORAGE_KEYS.COURSES, JSON.stringify(COURSES));
            localStorage.setItem(STORAGE_KEYS.EXTERNAL_DATA, JSON.stringify(externalData));
            localStorage.setItem(STORAGE_KEYS.ALL_DATA, JSON.stringify(allData));
            localStorage.setItem(STORAGE_KEYS.CURRENT_USER, currentUser);
            localStorage.setItem(STORAGE_KEYS.CURRENT_COURSE_INDEX, currentCourseIndex.toString());
            localStorage.setItem(STORAGE_KEYS.CURRENT_THEME_INDEX, currentThemeIndex.toString());
            localStorage.setItem(STORAGE_KEYS.TIMESTAMP, new Date().toISOString());
            console.log('✅ 数据已保存到本地存储');
        } catch (error) {
            console.error('❌ 保存到本地存储失败:', error);
            alert('数据保存失败，可能是因为存储空间不足。请导出Excel文件以防数据丢失。');
        }
    }
    
    // 从本地存储恢复数据
    function loadFromLocalStorage() {
        try {
            const savedCourses = localStorage.getItem(STORAGE_KEYS.COURSES);
            const savedExternalData = localStorage.getItem(STORAGE_KEYS.EXTERNAL_DATA);
            const savedAllData = localStorage.getItem(STORAGE_KEYS.ALL_DATA);
            const savedCurrentUser = localStorage.getItem(STORAGE_KEYS.CURRENT_USER);
            const savedCourseIndex = localStorage.getItem(STORAGE_KEYS.CURRENT_COURSE_INDEX);
            const savedThemeIndex = localStorage.getItem(STORAGE_KEYS.CURRENT_THEME_INDEX);
            const savedTimestamp = localStorage.getItem(STORAGE_KEYS.TIMESTAMP);
            
            if (savedCourses && savedExternalData && savedAllData) {
                COURSES = JSON.parse(savedCourses);
                externalData = JSON.parse(savedExternalData);
                allData = JSON.parse(savedAllData);
                currentUser = savedCurrentUser || 'tang';
                currentCourseIndex = parseInt(savedCourseIndex) || 0;
                currentThemeIndex = parseInt(savedThemeIndex) || 0;
                
                // 更新用户显示
                if (userDisplay) {
                    userDisplay.textContent = `切换用户: ${currentUser}`;
                }
                
                console.log('✅ 从本地存储恢复数据成功');
                if (savedTimestamp) {
                    const saveTime = new Date(savedTimestamp);
                    console.log('数据保存时间:', saveTime.toLocaleString('zh-CN'));
                    
                    // 显示恢复提示
                    const timeStr = saveTime.toLocaleString('zh-CN', {
                        month: '2-digit',
                        day: '2-digit',
                        hour: '2-digit',
                        minute: '2-digit'
                    });
                    alert(`已恢复上次保存的数据\n保存时间: ${timeStr}\n\n当前用户: ${currentUser}\n当前课程: ${COURSES[currentCourseIndex] || '无'}`);
                }
                return true;
            }
            console.log('本地存储中没有保存的数据');
            return false;
        } catch (error) {
            console.error('❌ 从本地存储恢复数据失败:', error);
            return false;
        }
    }
    
    // 清除本地存储
    function clearLocalStorage() {
        Object.values(STORAGE_KEYS).forEach(key => {
            localStorage.removeItem(key);
        });
        console.log('本地存储已清除');
    }

    // --- Initialization ---
    function initializeEvaluationData() {
        allData = {}; 
        USERS.forEach(user => {
            allData[user] = COURSES.map(() => ({
                themes: THEMES.map(() => ({ 
                    evaluated: false,
                    selection: null,
                    comment: ''
                }))
            }));
        });
        // 初始化后立即保存
        saveToLocalStorage();
    }

    // --- Excel Data Loading ---
    function handleExcelImport(event) {
        const file = event.target.files[0];
        if (!file) return;

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                
                externalData = [];
                COURSES = [];

                const firstSheetName = workbook.SheetNames[0];
                if (!firstSheetName) throw new Error("Excel文件为空或格式不正确。");
                
                // 使用 header: 1 选项来按数组方式读取，不依赖表头
                const firstSheet = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheetName], { header: 1 });

                console.log('第一个Sheet名称:', firstSheetName);
                console.log('总行数:', firstSheet.length);
                console.log('第一行（表头）:', firstSheet[0]);

                // 从第2行开始读取数据（跳过表头）
                for (let i = 1; i < firstSheet.length; i++) {
                    const row = firstSheet[i];
                    if (!row || row.length === 0) continue;

                    // 按列位置读取：A=课程名称, B=分类, C=老师, D=视频地址, E-J=逐字稿（6个单元格）
                    const courseName = row[0];  // A列
                    const category = row[1];     // B列
                    const instructor = row[2];   // C列
                    const videoUrl = row[3];     // D列
                    
                    // 合并E-J列的逐字稿内容（索引4-9）
                    const transcriptParts = [];
                    for (let col = 4; col <= 9; col++) {
                        if (row[col]) {
                            transcriptParts.push(row[col]);
                        }
                    }
                    const transcript = transcriptParts.join('');  // 合并所有部分
                    
                    if (!courseName) continue;

                    if (i === 1) {
                        console.log('第1个课程数据:');
                        console.log('  课程名称(A列):', courseName);
                        console.log('  课程分类(B列):', category);
                        console.log('  主讲老师(C列):', instructor);
                        console.log('  视频地址(D列):', videoUrl);
                        console.log('  逐字稿片段数:', transcriptParts.length);
                        console.log('  逐字稿总长度:', transcript.length);
                        console.log('  逐字稿(前100字符):', transcript.substring(0, 100));
                    }

                    COURSES.push(courseName);
                    externalData.push({
                        courseName: courseName,
                        instructor: instructor,
                        category: category,
                        videoUrl: videoUrl,
                        transcript: transcript,
                        themes: {}
                    });
                }

                workbook.SheetNames.forEach(sheetName => {
                    console.log('Processing theme sheet:', sheetName);
                    if (!THEMES.includes(sheetName)) return;

                    // 使用 header: 1 按数组方式读取
                    const sheetData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1 });
                    
                    // 从第2行开始读取（跳过表头）
                    for (let i = 1; i < sheetData.length; i++) {
                        const row = sheetData[i];
                        if (!row || row.length === 0) continue;
                        
                        // A列=课程名称，K-O列=5个AI模型的内容（索引10-14）
                        const courseName = row[0];  // A列
                        const courseIndex = COURSES.indexOf(courseName);
                        if (courseIndex === -1) continue;

                        const aiContent = {};
                        AI_MODELS.forEach((model, idx) => {
                            // K-O列对应索引10-14
                            const content = row[idx + 10];
                            // 空单元格保存为空字符串，不设置默认值
                            aiContent[model] = content || '';
                        });
                        externalData[courseIndex].themes[sheetName] = aiContent;
                    }
                });

                alert('Excel 数据导入成功!');
                initializeEvaluationData();
                currentCourseIndex = 0;
                currentThemeIndex = 0;
                saveToLocalStorage(); // 导入后立即保存
                renderAll();
            } catch (error) {
                console.error("处理Excel文件时出错:", error);
                alert(`处理Excel文件时出错: ${error.message}`);
            }
        };
        reader.readAsArrayBuffer(file);
    }

    // --- Rendering Functions ---
    function renderAll() {
        console.log('===== renderAll START =====');
        try {
            console.log('Step 1: Check COURSES');
            if (COURSES.length === 0) {
                console.log('COURSES为空，显示提示信息');
                courseNavContainer.innerHTML = '<p style="color: grey; margin: auto; font-weight: bold;">请先导入Excel文件</p>';
                mainContent.style.visibility = 'hidden';
                return;
            }
            
            console.log('Step 2: Set mainContent visible');
            mainContent.style.visibility = 'visible';
            
            console.log('Step 3: Call renderCourseNav');
            renderCourseNav();
            
            console.log('Step 4: Call renderLeftPanel');
            renderLeftPanel();
            
            console.log('Step 5: Call renderMiddlePanel');
            renderMiddlePanel();
            
            console.log('Step 6: Call renderRightPanel');
            renderRightPanel();
            
            console.log('Step 7: Call updateFooterButtons');
            updateFooterButtons();
            
            console.log('===== renderAll END =====');
        } catch (error) {
            console.error('renderAll ERROR:', error);
            console.error('Error stack:', error.stack);
        }
    }

    function renderCourseNav() {
        courseNavContainer.innerHTML = '';
        COURSES.forEach((courseName, index) => {
            const button = document.createElement('button');
            button.textContent = index + 1; // 显示序号（从1开始）
            button.dataset.courseIndex = index;
            button.title = courseName; // 鼠标悬停时显示完整课程名称
            
            const isEvaluated = allData[currentUser][index].themes.every(t => t.evaluated);
            let status = isEvaluated ? 'evaluated' : 'unevaluated';
            if (index === currentCourseIndex) status = 'evaluating';

            button.className = `status-${status}`;
            courseNavContainer.appendChild(button);
        });
    }

    function renderLeftPanel() {
        console.log('===== renderLeftPanel 开始执行 =====');
        console.log('当前课程索引:', currentCourseIndex);
        console.log('课程总数:', externalData.length);
        
        const courseData = externalData[currentCourseIndex];
        console.log('courseData 是否存在:', !!courseData);
        
        if (!courseData) {
            console.log('courseData 为空，函数返回');
            return;
        }
        
        console.log('课程名称:', courseData.courseName);
        console.log('主讲老师:', courseData.instructor);
        
        courseTitle.textContent = courseData.courseName;
        courseInstructor.textContent = `主讲老师: ${courseData.instructor}`;
        
        console.log('视频URL:', courseData.videoUrl);
        videoPlayer.src = courseData.videoUrl || '';
        console.log('videoPlayer.src 已设置为:', videoPlayer.src);

        // Format transcript
        const rawTranscript = courseData.transcript || '无逐字稿内容';
        console.log('rawTranscript 是否存在:', !!rawTranscript);
        console.log('rawTranscript 长度:', rawTranscript.length);
        console.log('rawTranscript 类型:', typeof rawTranscript);
        console.log('rawTranscript 前500字符:', rawTranscript.substring(0, 500));
        
        if (!rawTranscript || rawTranscript === '无逐字稿内容') {
            console.log('逐字稿为空，显示默认提示');
            transcriptContent.innerHTML = '<p>无逐字稿内容</p>';
            return;
        }
        
        // 格式化逐字稿
        console.log('开始调用 formatTranscript...');
        const formattedHTML = formatTranscript(rawTranscript);
        console.log('formatTranscript 返回值长度:', formattedHTML.length);
        console.log('formatTranscript 返回值前200字符:', formattedHTML.substring(0, 200));
        
        transcriptContent.innerHTML = formattedHTML;
        console.log('transcriptContent.innerHTML 已设置');
        console.log('===== renderLeftPanel 执行完毕 =====');
    }
    
    // 格式化逐字稿内容
    function formatTranscript(rawTranscript) {
        console.log('===== formatTranscript 开始 =====');
        console.log('输入长度:', rawTranscript.length);
        console.log('前500字符:', rawTranscript.substring(0, 500));
        console.log('包含换行符数量:', (rawTranscript.match(/\n/g) || []).length);
        
        // 尝试多种格式的逐字稿解析
        
        // 格式1: 标准字幕格式（序号 + 时间戳 + 文本）
        // 例如: "1\n00:00:00,000 --> 00:00:05,000\n文本内容"
        const subtitlePattern = /(\d+)\s+([\d:.,]+ --> [\d:.,]+)\s+([^\d]+?)(?=\d+\s+[\d:.,]+ -->|$)/gs;
        let matches = [...rawTranscript.matchAll(subtitlePattern)];
        
        console.log('标准字幕格式（有序号）匹配数量:', matches.length);
        if (matches.length > 0) {
            console.log('第一个匹配示例:', matches[0][0].substring(0, 100));
        }
        
        if (matches.length > 0) {
            console.log('使用标准字幕格式（有序号）');
            const formattedHTML = matches.map((match, idx) => {
                const [, number, timestamp, text] = match;
                if (idx < 3) {
                    console.log(`标准格式 ${idx + 1}: 序号=${number}, 时间=${timestamp}, 文本=${text.substring(0, 30)}...`);
                }
                return `<div class="transcript-line"><span class="line-number">${number}</span><span class="line-timestamp">${timestamp}</span><span class="line-text">${text.trim()}</span></div>`;
            }).join('');
            console.log('生成HTML行数:', matches.length);
            return formattedHTML;
        }
        
        // 格式1.5: 无序号的字幕格式（只有时间戳 + 文本）
        // 例如: "00:00:00,000 --> 00:00:05,000\n文本内容"
        const noNumberPattern = /([\d:.,]+ --> [\d:.,]+)\s+([^\d:,.-]+?)(?=[\d:.,]+ -->|$)/gs;
        let noNumberMatches = [...rawTranscript.matchAll(noNumberPattern)];
        
        console.log('无序号字幕格式匹配数量:', noNumberMatches.length);
        if (noNumberMatches.length > 0) {
            console.log('第一个匹配示例:', noNumberMatches[0][0].substring(0, 100));
        }
        
        if (noNumberMatches.length > 0) {
            console.log('使用无序号字幕格式');
            const formattedHTML = noNumberMatches.map((match, idx) => {
                const [, timestamp, text] = match;
                const number = idx + 1; // 自动生成序号
                if (idx < 3) {
                    console.log(`无序号格式 ${idx + 1}: 时间=${timestamp}, 文本=${text.substring(0, 30)}...`);
                }
                return `<div class="transcript-line"><span class="line-number">${number}</span><span class="line-timestamp">${timestamp}</span><span class="line-text">${text.trim()}</span></div>`;
            }).join('');
            console.log('生成HTML行数:', noNumberMatches.length);
            return formattedHTML;
        }
        
        // 格式2: 按行解析（单行或多行格式）
        const lines = rawTranscript.split(/\r?\n/).filter(line => line.trim());
        console.log('分割后的行数:', lines.length);
        if (lines.length > 0) {
            console.log('前3行内容:');
            lines.slice(0, 3).forEach((line, idx) => {
                console.log(`  行${idx}: ${line}`);
            });
        }
        
        let hasMatchedLines = false;
        const formattedLines = [];
        let autoNumber = 1; // 自动生成的序号
        
        for (let i = 0; i < lines.length; i++) {
            const line = lines[i].trim();
            if (!line) continue;
            
            // 尝试匹配单行格式（有序号）
            const singleLineMatch = line.match(/^(\d+)\s+([\d:,.-]+ --> [\d:,.-]+)\s+(.+)$/);
            
            if (singleLineMatch) {
                const [, number, timestamp, text] = singleLineMatch;
                if (formattedLines.length < 3) {
                    console.log(`单行格式（有序号）匹配 ${formattedLines.length + 1}: 序号=${number}, 时间=${timestamp}, 文本=${text.substring(0, 30)}...`);
                }
                formattedLines.push(`<div class="transcript-line"><span class="line-number">${number}</span><span class="line-timestamp">${timestamp}</span><span class="line-text">${text.trim()}</span></div>`);
                hasMatchedLines = true;
                continue;
            }
            
            // 尝试匹配单行格式（无序号）
            const singleLineNoNumberMatch = line.match(/^([\d:,.-]+ --> [\d:,.-]+)\s+(.+)$/);
            
            if (singleLineNoNumberMatch) {
                const [, timestamp, text] = singleLineNoNumberMatch;
                if (formattedLines.length < 3) {
                    console.log(`单行格式（无序号）匹配 ${formattedLines.length + 1}: 时间=${timestamp}, 文本=${text.substring(0, 30)}...`);
                }
                formattedLines.push(`<div class="transcript-line"><span class="line-number">${autoNumber++}</span><span class="line-timestamp">${timestamp}</span><span class="line-text">${text.trim()}</span></div>`);
                hasMatchedLines = true;
                continue;
            }
            
            // 尝试匹配多行格式中的序号行
            const numberMatch = line.match(/^(\d+)$/);
            if (numberMatch && i + 2 < lines.length) {
                const number = numberMatch[1];
                const nextLine = lines[i + 1].trim();
                const textLine = lines[i + 2].trim();
                
                // 检查下一行是否是时间戳
                const timestampMatch = nextLine.match(/^([\d:,.-]+ --> [\d:,.-]+)$/);
                
                if (timestampMatch) {
                    const timestamp = timestampMatch[1];
                    // 收集后续的文本行（直到遇到下一个序号或时间戳）
                    let text = textLine;
                    let j = i + 3;
                    while (j < lines.length && !lines[j].trim().match(/^\d+$/) && !lines[j].trim().match(/^[\d:,.-]+ --> [\d:,.-]+$/)) {
                        if (lines[j].trim()) {
                            text += ' ' + lines[j].trim();
                        }
                        j++;
                    }
                    
                    if (formattedLines.length < 3) {
                        console.log(`多行格式（有序号）匹配 ${formattedLines.length + 1}: 序号=${number}, 时间=${timestamp}, 文本=${text.substring(0, 30)}...`);
                    }
                    formattedLines.push(`<div class="transcript-line"><span class="line-number">${number}</span><span class="line-timestamp">${timestamp}</span><span class="line-text">${text.trim()}</span></div>`);
                    hasMatchedLines = true;
                    i = j - 1; // 跳过已处理的行
                    continue;
                }
            }
            
            // 尝试匹配多行格式中的时间戳行（无序号）
            const timestampOnlyMatch = line.match(/^([\d:,.-]+ --> [\d:,.-]+)$/);
            if (timestampOnlyMatch && i + 1 < lines.length) {
                const timestamp = timestampOnlyMatch[1];
                // 收集后续的文本行（直到遇到下一个时间戳）
                let text = '';
                let j = i + 1;
                while (j < lines.length && !lines[j].trim().match(/^[\d:,.-]+ --> [\d:,.-]+$/)) {
                    if (lines[j].trim()) {
                        text += (text ? ' ' : '') + lines[j].trim();
                    }
                    j++;
                }
                
                if (text) {
                    if (formattedLines.length < 3) {
                        console.log(`多行格式（无序号）匹配 ${formattedLines.length + 1}: 时间=${timestamp}, 文本=${text.substring(0, 30)}...`);
                    }
                    formattedLines.push(`<div class="transcript-line"><span class="line-number">${autoNumber++}</span><span class="line-timestamp">${timestamp}</span><span class="line-text">${text.trim()}</span></div>`);
                    hasMatchedLines = true;
                    i = j - 1; // 跳过已处理的行
                    continue;
                }
            }
            
            // 如果都不匹配，作为普通文本行
            if (!hasMatchedLines) {
                if (formattedLines.length < 3) {
                    console.log(`纯文本行 ${formattedLines.length + 1}: ${line.substring(0, 50)}...`);
                }
                formattedLines.push(`<div class="transcript-line"><span class="line-text-full">${line}</span></div>`);
            }
        }
        
        if (formattedLines.length > 0) {
            console.log('使用逐行解析格式，生成HTML行数:', formattedLines.length);
            console.log('hasMatchedLines:', hasMatchedLines);
            return formattedLines.join('');
        }
        
        // 如果所有格式都不匹配，返回原始文本
        console.log('无法识别格式，返回原始文本');
        return `<div class="transcript-line"><span class="line-text-full">${rawTranscript}</span></div>`;
    }

    function renderMiddlePanel() {
        middlePanelNav.innerHTML = '';
        const courseThemes = allData[currentUser][currentCourseIndex].themes;
        THEMES.forEach((themeName, index) => {
            const button = document.createElement('button');
            button.dataset.themeIndex = index;
            
            // 后4个主题（索引4-7）设置为禁用状态
            const isDisabled = index >= 4;
            
            if (isDisabled) {
                button.className = 'disabled';
                button.disabled = true;
            } else {
                button.className = index === currentThemeIndex ? 'active' : '';
            }
            
            const themeState = courseThemes[index];
            button.innerHTML = `<span class="status-icon">${themeState.evaluated ? '✔' : '○'}</span> ${themeName}`;
            middlePanelNav.appendChild(button);
        });
    }

    function renderRightPanel() {
        const themeName = THEMES[currentThemeIndex];
        const evalData = allData[currentUser][currentCourseIndex].themes[currentThemeIndex];
        currentThemeTitle.textContent = `正在评估：${themeName}`;
        renderAiTabs(themeName);
        renderRadioButtons(evalData.selection);
        commentTextarea.value = evalData.comment;
    }

    function renderAiTabs(themeName) {
        aiTabsContainer.innerHTML = '';
        AI_MODELS.forEach(model => {
            const tab = document.createElement('div');
            tab.className = 'tab-main';
            tab.textContent = model;
            tab.dataset.model = model;
            aiTabsContainer.appendChild(tab);
        });
        const firstTab = aiTabsContainer.firstChild;
        if (firstTab) {
            firstTab.classList.add('active');
            const courseData = externalData[currentCourseIndex];
            const content = courseData?.themes[themeName]?.[firstTab.dataset.model] || '';
            
            // 根据主题类型选择不同的格式化方式
            if (themeName === '术语说明') {
                aiContentDisplay.innerHTML = formatTerminologyContent(content, themeName);
            } else if (themeName === '课程大纲') {
                const html = formatMindMapContent(content);
                aiContentDisplay.innerHTML = html;
                // 绑定时间戳点击事件（如果有）
                setTimeout(() => setupOutlineTimestampClick(), 0);
            } else if (themeName === '内容要点') {
                aiContentDisplay.innerHTML = formatOutlineContent(content);
                // 绑定时间轴点击事件
                setTimeout(() => setupTimelineClick(), 0);
            } else if (themeName === '标签') {
                aiContentDisplay.innerHTML = formatTagsContent(content);
            } else if (themeName === '课程特色') {
                aiContentDisplay.innerHTML = formatFeaturesContent(content);
            } else if (themeName === '学习收益') {
                aiContentDisplay.innerHTML = formatBenefitsContent(content);
            } else if (themeName === '机会策演') {
                aiContentDisplay.innerHTML = formatOpportunityContent(content);
            } else {
                // 默认处理（内容简介）
                if (!content || content.trim() === '') {
                    aiContentDisplay.innerHTML = '<div class="empty-message"><p>无相关内容</p></div>';
                } else if (content.includes('该模型生成失败') || content.includes('生成失败')) {
                    aiContentDisplay.innerHTML = '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
                } else {
                    aiContentDisplay.textContent = content;
                }
            }
        }
    }

    function renderRadioButtons(selection) {
        modelSelectionRadios.innerHTML = '';
        const options = [...AI_MODELS, '均不符合要求'];
        options.forEach(option => {
            const div = document.createElement('div');
            const radio = document.createElement('input');
            radio.type = 'radio';
            radio.name = 'model-choice';
            radio.value = option;
            radio.id = `radio-${option}`;
            if (option === selection) radio.checked = true;
            div.appendChild(radio);

            const label = document.createElement('label');
            label.htmlFor = `radio-${option}`;
            label.textContent = option;
            div.appendChild(label);
            modelSelectionRadios.appendChild(div);
        });
    }

    function updateFooterButtons() {
        if (COURSES.length === 0) {
            saveSectionButton.disabled = true;
            exportExcelButton.disabled = true;
            return;
        }
        const currentCourseEvals = allData[currentUser][currentCourseIndex].themes;
        saveSectionButton.disabled = !currentCourseEvals.every(t => t.evaluated);
        
        const allCoursesEvaluated = allData[currentUser].every(course => course.themes.every(t => t.evaluated));
        exportExcelButton.disabled = !allCoursesEvaluated;
    }

    // --- Event Handlers ---
    
    // 格式化课程特色内容
    function formatFeaturesContent(content) {
        console.log('===== 格式化课程特色 =====');
        
        // 检查空数据
        if (!content || content.trim() === '') {
            console.log('课程特色数据为空');
            return '<div class="empty-message"><p>无课程特色内容</p></div>';
        }
        
        // 检查失败数据
        if (content.includes('该模型生成失败') || content.includes('生成失败')) {
            console.log('课程特色生成失败');
            return '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
        }
        
        console.log('原始内容（前300字符）:', content.substring(0, 300));
        
        // 匹配格式：标题：内容
        // 标题通常是中文词汇后跟冒号
        const featurePattern = /([^：\n]+)：([^：]*?)(?=\n[^：\n]+：|\s*$)/gs;
        const matches = [...content.matchAll(featurePattern)];
        
        console.log('匹配到的特色数量:', matches.length);
        
        if (matches.length === 0) {
            // 如果没有匹配到，尝试按换行符分割
            const lines = content.split(/\n+/).filter(line => line.trim());
            if (lines.length > 0) {
                let html = '<div class="features-container">';
                lines.forEach(line => {
                    const colonIndex = line.indexOf('：');
                    if (colonIndex > 0 && colonIndex < 20) {
                        const title = line.substring(0, colonIndex + 1);
                        const desc = line.substring(colonIndex + 1).trim();
                        html += '<div class="feature-item">';
                        html += `<span class="feature-title">${title}</span>`;
                        html += `<span class="feature-content">${desc}</span>`;
                        html += '</div>';
                    } else {
                        html += `<div class="feature-item">${line}</div>`;
                    }
                });
                html += '</div>';
                return html;
            }
            return `<p>${content}</p>`;
        }
        
        let html = '<div class="features-container">';
        
        matches.forEach((match, index) => {
            const title = match[1].trim();
            const description = match[2].trim();
            
            console.log(`特色${index + 1}:`);
            console.log(`  标题: ${title}`);
            console.log(`  描述（前50字符）: ${description.substring(0, 50)}`);
            
            html += '<div class="feature-item">';
            html += `<span class="feature-title">${title}：</span>`;
            html += `<span class="feature-content">${description}</span>`;
            html += '</div>';
        });
        
        html += '</div>';
        
        console.log('生成的HTML长度:', html.length);
        console.log('===== 课程特色格式化完成 =====');
        return html;
    }
    
    // 格式化学习收益内容
    function formatBenefitsContent(content) {
        console.log('===== 格式化学习收益 =====');
        
        // 检查空数据
        if (!content || content.trim() === '') {
            console.log('学习收益数据为空');
            return '<div class="empty-message"><p>无学习收益内容</p></div>';
        }
        
        // 检查失败数据
        if (content.includes('该模型生成失败') || content.includes('生成失败')) {
            console.log('学习收益生成失败');
            return '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
        }
        
        console.log('原始内容（前300字符）:', content.substring(0, 300));
        
        // 按换行符分割，每行作为一个收益点
        const lines = content.split(/\n+/).filter(line => line.trim());
        
        console.log('分割后的收益数量:', lines.length);
        
        if (lines.length === 0) {
            return `<p>${content}</p>`;
        }
        
        let html = '<div class="features-container">';
        
        lines.forEach((line, index) => {
            const trimmedLine = line.trim();
            
            // 移除开头的序号、项目符号等（如 "1. ", "- ", "• " 等）
            const cleanedLine = trimmedLine.replace(/^[\d\-•·→➤]+[\.\s]*/, '').trim();
            
            console.log(`收益${index + 1}: ${cleanedLine.substring(0, 50)}`);
            
            // 检查是否有冒号，如果有则分离标题和内容
            const colonIndex = cleanedLine.search(/[：:]/);
            
            html += '<div class="feature-item">';
            
            if (colonIndex > 0 && colonIndex < 30) {
                const title = cleanedLine.substring(0, colonIndex).trim();
                const desc = cleanedLine.substring(colonIndex + 1).trim();
                html += `<span class="feature-title">${title}：</span>`;
                html += `<span class="feature-content">${desc}</span>`;
            } else {
                // 没有冒号，整行作为内容
                html += `<span class="feature-content">${cleanedLine}</span>`;
            }
            
            html += '</div>';
        });
        
        html += '</div>';
        
        console.log('生成的HTML长度:', html.length);
        console.log('===== 学习收益格式化完成 =====');
        return html;
    }
    
    // 格式化机会策演内容
    function formatOpportunityContent(content) {
        console.log('===== 格式化机会策演 =====');
        
        // 检查空数据
        if (!content || content.trim() === '') {
            console.log('机会策演数据为空');
            return '<div class="empty-message"><p>无机会策演内容</p></div>';
        }
        
        // 检查失败数据
        if (content.includes('该模型生成失败') || content.includes('生成失败')) {
            console.log('机会策演生成失败');
            return '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
        }
        
        console.log('原始内容长度:', content.length);
        
        let html = '<div class="opportunity-container">';
        
        // 预处理：检测分块点
        // 1. 标准的"机会蓝图："标记
        // 2. 在"专家建议"或"主要风险"之后出现的"机会概述"或"机会蓝图"
        
        // 在特定位置插入分隔标记
        let processedContent = content;
        
        // 先统计"机会蓝图："的数量
        const blueprintMatches = [...content.matchAll(/机会蓝图[：:]/g)];
        const blueprintCount = blueprintMatches.length;
        
        console.log('检测到标准"机会蓝图："数量:', blueprintCount);
        
        // 检测特殊分块情况：专家建议/主要风险 后面跟着 机会概述/机会蓝图
        const specialSplitPattern = /([专主]家?建议|主要风险)[：:][\s\S]*?(?=\n(?:机会概述|机会蓝图|\d+\.\s*机会概述))/g;
        const specialMatches = [...content.matchAll(specialSplitPattern)];
        
        console.log('检测到特殊分块位置数量:', specialMatches.length);
        
        // 在符合条件的位置前插入分隔符
        processedContent = processedContent.replace(
            /((?:[专主]家?建议|主要风险)[：:][\s\S]*?)\n((?:机会概述|机会蓝图|\d+\.\s*机会概述))/g,
            '$1\n<<<SPLIT_BLOCK>>>$2'
        );
        
        // 也在标准的"机会蓝图："前插入分隔符（除了第一个）
        let firstBlueprint = true;
        processedContent = processedContent.replace(/机会蓝图[：:]/g, (match) => {
            if (firstBlueprint) {
                firstBlueprint = false;
                return match;
            }
            return '<<<SPLIT_BLOCK>>>' + match;
        });
        
        // 按分隔符分割内容
        const blocks = processedContent.split('<<<SPLIT_BLOCK>>>');
        const totalBlocks = blocks.filter(b => b.trim()).length;
        
        console.log('分割成', totalBlocks, '个块');
        
        if (totalBlocks === 1) {
            // 只有一个块
            html += formatSingleOpportunity(blocks[0], true);
        } else {
            // 多个块
            blocks.forEach((block, index) => {
                if (block.trim()) {
                    console.log(`处理第${index + 1}个机会块，长度:`, block.length);
                    // 检测这个块是否包含"机会蓝图："
                    const hasBlueprint = /机会蓝图[：:]/.test(block);
                    html += formatSingleOpportunity(block, hasBlueprint);
                }
            });
        }
        
        html += '</div>';
        
        console.log('===== 机会策演格式化完成 =====');
        return html;
    }
    
    // 格式化单个机会蓝图
    function formatSingleOpportunity(content, hasBlueprint) {
        let html = '<div class="opportunity-block">';
        
        // 1. 提取机会蓝图
        if (hasBlueprint) {
            const blueprintMatch = content.match(/机会蓝图[：:]\s*(.+?)(?=\n|$)/);
            if (blueprintMatch) {
                const blueprintName = blueprintMatch[1].trim().replace(/^[\[\]]+|[\[\]]+$/g, '');
                console.log('机会蓝图名称:', blueprintName);
                html += '<div class="opportunity-blueprint">';
                html += '<div class="opportunity-blueprint-title">机会蓝图</div>';
                html += `<div class="opportunity-blueprint-name">${blueprintName}</div>`;
                html += '</div>';
            }
        } else {
            // 没有标准的"机会蓝图："，但可能有"机会概述"作为开头
            const overviewMatch = content.match(/^[\s]*(?:\d+\.\s*)?(机会概述)/);
            if (overviewMatch) {
                console.log('检测到机会概述开头，作为机会蓝图');
                html += '<div class="opportunity-blueprint">';
                html += '<div class="opportunity-blueprint-title">机会策演</div>';
                html += `<div class="opportunity-blueprint-name">新机会方案</div>`;
                html += '</div>';
            }
        }
        
        // 2. 按一级标题分割（1. 2. 3. 等，或者直接的关键词标题）
        const sectionPattern = /(?:^|\n)(?:(\d+)\.\s*)?([机核启风专主][会心动险家要][概能险建][述力][：:]|资源匹配|市场需求|理论支撑|内容\/?产品策略|引流\/?营销策略|变现路径|核心技能|核心工具|主要风险|专家建议)[\s]*([^\n]*)([\s\S]*?)(?=\n(?:\d+\.\s*)?(?:[机核启风专主][会心动险家要][概能险建][述力][：:]|资源匹配|市场需求|理论支撑|内容\/?产品策略|引流\/?营销策略|变现路径|核心技能|核心工具|主要风险|专家建议)|\s*$)/g;
        
        const sections = [...content.matchAll(sectionPattern)];
        
        console.log('匹配到的标题数量:', sections.length);
        
        if (sections.length === 0) {
            // 尝试标准的数字标题匹配
            const standardPattern = /(\d+)\.\s*([^\n]+)([\s\S]*?)(?=\n\d+\.\s+|\s*$)/g;
            const standardSections = [...content.matchAll(standardPattern)];
            
            if (standardSections.length > 0) {
                console.log('使用标准数字标题匹配，数量:', standardSections.length);
                standardSections.forEach((section) => {
                    html += formatOpportunitySection(section[1], section[2].trim(), section[3].trim());
                });
            } else {
                console.log('没有匹配到任何标题格式');
                // 如果没有标准格式，按段落显示
                const paragraphs = content.split(/\n+/).filter(p => p.trim() && !p.includes('机会蓝图'));
                paragraphs.forEach(para => {
                    html += `<div style="padding: 15px; line-height: 1.8;">${para}</div>`;
                });
            }
        } else {
            let sectionNumber = 1;
            sections.forEach((section) => {
                const number = section[1] || sectionNumber++;
                const titleKeyword = section[2].trim();
                const titleExtra = section[3].trim();
                const body = section[4].trim();
                
                // 组合完整标题
                const fullTitle = titleKeyword + (titleExtra ? ' ' + titleExtra : '');
                
                console.log(`标题 ${number}: ${fullTitle.substring(0, 50)}`);
                html += formatOpportunitySection(number, fullTitle, body);
            });
        }
        
        html += '</div>'; // opportunity-block
        return html;
    }
    
    // 格式化单个section
    function formatOpportunitySection(sectionNumber, sectionTitle, sectionBody) {
        let html = '';
        
        // 提取标题中的方括号描述
        const titleDescMatch = sectionTitle.match(/(.+?)\s*\[(.+?)\]/);
        let mainTitle = sectionTitle;
        let titleDesc = '';
        
        if (titleDescMatch) {
            mainTitle = titleDescMatch[1].trim();
            titleDesc = titleDescMatch[2].trim();
        }
        
        html += '<div class="opportunity-section">';
        html += '<div class="opportunity-section-header">';
        html += `<span class="opportunity-section-number">${sectionNumber}</span>`;
        html += `<span class="opportunity-section-title">${mainTitle}</span>`;
        html += '</div>';
        
        html += '<div class="opportunity-section-content">';
        
        // 如果有标题描述，显示它
        if (titleDesc) {
            html += `<div class="opportunity-section-desc"><span class="opportunity-description">${titleDesc}</span></div>`;
        }
        
        // 解析二级内容（○ 开头的项）
        const lines = sectionBody.split(/\n/);
        let currentSubsection = null;
        let pendingContent = [];
        
        lines.forEach((line) => {
            const trimmedLine = line.trim();
            if (!trimmedLine) return;
            
            // 检查是否是二级标题（○ 或 ● 开头）
            const subsectionMatch = trimmedLine.match(/^[○●•]\s*(.+?)[：:]\s*(.*)$/);
            
            if (subsectionMatch) {
                // 先输出之前累积的普通内容
                if (pendingContent.length > 0) {
                    pendingContent.forEach(p => {
                        html += `<p class="opportunity-section-desc">${p}</p>`;
                    });
                    pendingContent = [];
                }
                
                // 关闭之前的二级标题
                if (currentSubsection) {
                    html += '</div></div>';
                }
                
                const subsectionTitle = subsectionMatch[1].trim();
                let subsectionContent = subsectionMatch[2].trim();
                
                // 处理方括号内容
                subsectionContent = subsectionContent.replace(/\[(.+?)\]/g, '<span class="opportunity-description">[$1]</span>');
                
                html += '<div class="opportunity-subsection">';
                html += `<div class="opportunity-subsection-title">${subsectionTitle}</div>`;
                html += `<div class="opportunity-subsection-content">${subsectionContent}`;
                
                currentSubsection = true;
            } else if (currentSubsection) {
                // 属于当前二级标题的内容
                let continuedContent = trimmedLine.replace(/\[(.+?)\]/g, '<span class="opportunity-description">[$1]</span>');
                html += ` ${continuedContent}`;
            } else {
                // 不属于任何二级标题的普通内容
                let paragraphContent = trimmedLine.replace(/\[(.+?)\]/g, '<span class="opportunity-description">[$1]</span>');
                pendingContent.push(paragraphContent);
            }
        });
        
        // 输出剩余的普通内容
        if (pendingContent.length > 0) {
            pendingContent.forEach(p => {
                html += `<p class="opportunity-section-desc">${p}</p>`;
            });
        }
        
        // 关闭最后一个二级标题
        if (currentSubsection) {
            html += '</div></div>';
        }
        
        html += '</div>'; // opportunity-section-content
        html += '</div>'; // opportunity-section
        
        return html;
    }
    
    // 格式化标签内容
    function formatTagsContent(content) {
        console.log('===== 格式化标签 =====');
        
        // 检查空数据
        if (!content || content.trim() === '') {
            console.log('标签数据为空');
            return '<div class="empty-message"><p>无标签内容</p></div>';
        }
        
        // 检查失败数据
        if (content.includes('该模型生成失败') || content.includes('生成失败')) {
            console.log('标签生成失败');
            return '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
        }
        
        console.log('原始内容:', content);
        
        // 分割标签：按换行符分割（每行一个标签）
        const rawTags = content.split(/\n+/).filter(tag => tag.trim());
        
        console.log('分割后的标签数量:', rawTags.length);
        
        // 清理每个标签：
        // 1. 去掉括号及其内容：(xxx)
        // 2. 去掉破折号及其后面的内容：- xxx
        const cleanTags = rawTags.map(tag => {
            // 先去掉破折号及其后面的内容
            let cleaned = tag.replace(/\s*[-—–]\s*.*/g, '').trim();
            // 再去掉括号及其内容
            cleaned = cleaned.replace(/\s*[（(][^）)]*[）)]\s*/g, '').trim();
            return cleaned;
        }).filter(tag => tag.length > 0);  // 过滤掉空标签
        
        console.log('清理后的标签:', cleanTags);
        
        if (cleanTags.length === 0) {
            return `<p>${content}</p>`;
        }
        
        let html = '<div class="tags-container">';
        
        cleanTags.forEach((tag, index) => {
            html += `<span class="tag-item">${tag}</span>`;
        });
        
        html += '</div>';
        
        console.log('生成的HTML长度:', html.length);
        console.log('===== 标签格式化完成 =====');
        return html;
    }
    
    // 将时间戳转换为秒数
    function timestampToSeconds(timestamp) {
        const parts = timestamp.split(':');
        if (parts.length === 3) {
            // HH:MM:SS
            return parseInt(parts[0]) * 3600 + parseInt(parts[1]) * 60 + parseInt(parts[2]);
        } else if (parts.length === 2) {
            // MM:SS
            return parseInt(parts[0]) * 60 + parseInt(parts[1]);
        }
        return 0;
    }
    
    // 格式化课程大纲内容（时间轴样式）
    function formatOutlineContent(content) {
        console.log('===== 格式化内容要点（时间轴）=====');
        
        // 检查空数据
        if (!content || content.trim() === '') {
            console.log('内容要点数据为空');
            return '<div class="empty-message"><p>无内容要点</p></div>';
        }
        
        // 检查失败数据
        if (content.includes('该模型生成失败') || content.includes('生成失败')) {
            console.log('内容要点生成失败');
            return '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
        }
        
        console.log('原始内容（前300字符）:', content.substring(0, 300));
        
        // 解析格式：[时间戳] 标题 描述文本
        // 兼容两种格式：[HH:MM:SS] 和 [MM:SS]
        const timelinePattern = /\[(\d{1,2}:\d{2}(?::\d{2})?)\]\s*([^\[]+?)(?=\[|$)/gs;
        const matches = [...content.matchAll(timelinePattern)];
        
        console.log('匹配到的时间段数量:', matches.length);
        
        if (matches.length === 0) {
            console.log('没有匹配到时间段，返回原始内容');
            return `<p>${content}</p>`;
        }
        
        let html = '<div class="timeline-container">';
        
        matches.forEach((match, index) => {
            const originalTimestamp = match[1];  // 原始时间戳（用于显示）
            let timestamp = originalTimestamp;  // 时间戳
            const fullText = match[2].trim();  // 完整文本
            
            // 标准化时间戳：如果是 MM:SS 格式，补充为 00:MM:SS（用于计算秒数）
            let normalizedTimestamp = timestamp;
            if (timestamp.split(':').length === 2) {
                normalizedTimestamp = '00:' + timestamp;
                console.log(`时间段${index}: [${timestamp}] -> 标准化为 [${normalizedTimestamp}]`);
            } else {
                console.log(`时间段${index}: [${timestamp}]`);
            }
            
            // 计算秒数
            const seconds = timestampToSeconds(normalizedTimestamp);
            
            console.log(`  完整文本（前100字符）: ${fullText.substring(0, 100)}`);
            console.log(`  跳转秒数: ${seconds}`);
            
            // 尝试分离标题和描述
            // 假设第一句话（到第一个句号或换行）为标题，其余为描述
            const sentenceEnd = fullText.search(/[。\n]/);
            let title, description;
            
            if (sentenceEnd > 0 && sentenceEnd < 100) {
                title = fullText.substring(0, sentenceEnd + 1).trim();
                description = fullText.substring(sentenceEnd + 1).trim();
            } else {
                // 如果找不到合适的分割点，尝试按空格分割（取前面部分作为标题）
                const words = fullText.split(/\s+/);
                if (words.length > 10) {
                    title = words.slice(0, 8).join(' ');
                    description = words.slice(8).join(' ');
                } else {
                    title = fullText;
                    description = '';
                }
            }
            
            console.log(`  标题: ${title}`);
            console.log(`  描述（前50字符）: ${description.substring(0, 50)}`);
            
            // 添加 data-time 属性用于点击跳转
            html += `<div class="timeline-item" data-time="${seconds}">`;
            html += '<div class="timeline-dot"></div>';
            html += '<div class="timeline-content">';
            html += `<div class="timeline-time">${originalTimestamp}</div>`;
            html += `<div class="timeline-title">${title}</div>`;
            if (description) {
                html += `<p class="timeline-description">${description}</p>`;
            }
            html += '</div>';
            html += '</div>';
        });
        
        html += '</div>';
        console.log('生成的HTML长度:', html.length);
        console.log('===== 格式化完成 =====');
        return html;
    }
    
    // 格式化术语说明内容
    function formatTerminologyContent(content, themeName) {
        // 只对"术语说明"主题进行格式化
        if (themeName !== '术语说明') {
            return content;
        }
        
        console.log('===== 格式化术语说明 =====');
        console.log('原始内容（前300字符）:', content.substring(0, 300));
        
        // 检查是否为空数据
        if (!content || content.trim() === '' || content.trim() === '(无内容)') {
            console.log('术语说明数据为空');
            return '<div class="empty-message"><p>无数字化相关术语说明</p></div>';
        }
        
        // 检查是否为失败数据
        if (content.includes('该模型生成失败') || content.includes('生成失败')) {
            console.log('术语说明生成失败');
            return '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
        }
        
        let formatted = content;
        
        // 模式1: "术语名称 解释：" -> 去掉"解释"
        formatted = formatted.replace(/([^\s\d]+?)\s*解释：/g, '$1：');
        
        // 按不同模式分割术语
        // 尝试匹配：术语名称（可能带拼音/注释）：内容
        const termPattern = /([^：\n]+)：([^：]*?)(?=\n[^：\n]+：|\s*$)/gs;
        const matches = [...formatted.matchAll(termPattern)];
        
        console.log('匹配到的术语数量:', matches.length);
        
        if (matches.length === 0) {
            // 如果正则匹配失败，尝试按换行或句号分割
            const lines = formatted.split(/\n+|(?<=。)\s*(?=\d+\.|[^\s\d])/);
            const filteredLines = lines.filter(line => line.trim());
            
            if (filteredLines.length > 0) {
                let html = '<div class="features-container">';
                filteredLines.forEach(line => {
                    const colonIndex = line.search(/[：:]/);
                    if (colonIndex > 0 && colonIndex < 30) {
                        const title = line.substring(0, colonIndex).trim();
                        const desc = line.substring(colonIndex + 1).trim();
                        html += '<div class="feature-item">';
                        html += `<span class="feature-title">${title}：</span>`;
                        html += `<span class="feature-content">${desc}</span>`;
                        html += '</div>';
                    } else {
                        html += `<div class="feature-item">${line}</div>`;
                    }
                });
                html += '</div>';
                console.log('===== 术语说明格式化完成（备用方案）=====');
                return html;
            }
            return `<p>${content}</p>`;
        }
        
        let html = '<div class="features-container">';
        
        matches.forEach((match, index) => {
            let title = match[1].trim();
            const description = match[2].trim();
            
            // 清理标题中的数字序号（如 "1. "）
            title = title.replace(/^\d+\.\s*/, '');
            
            console.log(`术语${index + 1}:`);
            console.log(`  标题: ${title}`);
            console.log(`  描述（前50字符）: ${description.substring(0, 50)}`);
            
            html += '<div class="feature-item">';
            html += `<span class="feature-title">${title}：</span>`;
            html += `<span class="feature-content">${description}</span>`;
            html += '</div>';
        });
        
        html += '</div>';
        
        console.log('生成的HTML长度:', html.length);
        console.log('===== 术语说明格式化完成 =====');
        return html;
    }
    
    // 解析课程大纲内容（支持Markdown和纯文本两种格式）
    function parseCourseOutline(content) {
        console.log('===== 解析课程大纲 =====');
        
        const outline = [];
        
        // 优先检测是否为 Markdown 格式（包含 # 标题）
        const hasMarkdownHeaders = /^#{1,6}\s+/m.test(content);
        
        if (hasMarkdownHeaders) {
            console.log('检测到 Markdown 格式，将以 # 符号确定层级');
            return parseMarkdownOutline(content);
        }
        
        // 检测是否包含章节信息（第一章、1.1等）
        const hasChapterInfo = /第[一二三四五六七八九十百]+章|^\d+\.\d+/m.test(content);
        
        if (hasChapterInfo) {
            console.log('检测到章节格式（第一章、1.1等）');
            return parseChapterOutline(content);
        }
        
        console.log('检测到纯文本格式');
        return parsePlainTextOutline(content);
    }
    
    // 解析章节格式的大纲（第一章、1.1等）
    function parseChapterOutline(content) {
        const lines = content.split('\n');
        const outline = [];
        let isFirstLine = true;
        
        lines.forEach((line, index) => {
            line = line.trim();
            if (!line) return;
            
            // 1. 第一行作为中心标题 (level 1)
            if (isFirstLine) {
                outline.push({
                    level: 1,
                    text: line,
                    timestamp: null,
                    hasTimestamp: false
                });
                isFirstLine = false;
                console.log(`中心标题: ${line}`);
                return;
            }
            
            // 2. 检测时间戳 [HH:MM:SS.mmm] - 第三层级 (level 4)
            const timestampMatch = line.match(/^\[(\d{2}:\d{2}:\d{2}\.\d{3})\]\s*(.+)$/);
            if (timestampMatch) {
                outline.push({
                    level: 4,
                    text: timestampMatch[2].trim(),
                    timestamp: timestampMatch[1],
                    hasTimestamp: true
                });
                console.log(`时间戳节点 (level 4): ${timestampMatch[1]} ${timestampMatch[2].substring(0, 30)}`);
                return;
            }
            
            // 3. 检测章节号（第一章、第二章等）- 第一层级 (level 2)
            const chapterMatch = line.match(/^(第[一二三四五六七八九十百]+章)/);
            if (chapterMatch) {
                outline.push({
                    level: 2,
                    text: line,
                    timestamp: null,
                    hasTimestamp: false
                });
                console.log(`章节 (level 2): ${line}`);
                return;
            }
            
            // 3.5. 检测附录（附录：xxx）- 第一层级 (level 2)
            const appendixMatch = line.match(/^附录[：:]/);
            if (appendixMatch) {
                outline.push({
                    level: 2,
                    text: line,
                    timestamp: null,
                    hasTimestamp: false
                });
                console.log(`附录 (level 2): ${line}`);
                return;
            }
            
            // 4. 检测小节号（1.1、1.2、2.1等）- 第二层级 (level 3)
            const sectionMatch = line.match(/^\d+\.\d+/);
            if (sectionMatch) {
                outline.push({
                    level: 3,
                    text: line,
                    timestamp: null,
                    hasTimestamp: false
                });
                console.log(`小节 (level 3): ${line}`);
                return;
            }
            
            // 5. 其他内容作为普通文本（根据上下文判断层级）
            // 如果前一个是时间戳，当前可能是章节或小节的开始
            const prevItem = outline.length > 0 ? outline[outline.length - 1] : null;
            
            if (!prevItem) {
                outline.push({
                    level: 2,
                    text: line,
                    timestamp: null,
                    hasTimestamp: false
                });
            } else if (prevItem.hasTimestamp) {
                // 前一个是时间戳，当前可能是新的章节或小节
                outline.push({
                    level: 2,
                    text: line,
                    timestamp: null,
                    hasTimestamp: false
                });
            } else {
                // 继续前一个的层级或作为子项
                outline.push({
                    level: Math.min(prevItem.level + 1, 5),
                    text: line,
                    timestamp: null,
                    hasTimestamp: false
                });
            }
        });
        
        console.log('章节格式解析完成，节点数:', outline.length);
        return outline;
    }
    
    // 解析 Markdown 格式的大纲
    function parseMarkdownOutline(content) {
        const lines = content.split('\n');
        const outline = [];
        
        lines.forEach(line => {
            line = line.trim();
            if (!line) return;
            
            // 匹配 Markdown 标题（# ## ### ####）
            const headerMatch = line.match(/^(#{1,6})\s+(.+)$/);
            if (headerMatch) {
                const level = headerMatch[1].length; // # 的数量
                const text = headerMatch[2].trim();
                
                // 提取时间戳（如果有）
                const timeMatch = text.match(/\[(\d{2}:\d{2}:\d{2}\.\d{3})\]\s*(.+)/);
                
                if (timeMatch) {
                    outline.push({
                        level: level,
                        text: timeMatch[2].trim(),
                        timestamp: timeMatch[1],
                        hasTimestamp: true
                    });
                } else {
                    outline.push({
                        level: level,
                        text: text,
                        timestamp: null,
                        hasTimestamp: false
                    });
                }
            }
        });
        
        console.log('Markdown 解析完成，节点数:', outline.length);
        return outline;
    }
    
    // 解析纯文本格式的大纲
    function parsePlainTextOutline(content) {
        const lines = content.split('\n');
        const outline = [];
        let currentLevel = 0;
        let levelStack = []; // 用于追踪层级
        
        lines.forEach((line, index) => {
            line = line.trim();
            if (!line) return;
            
            // 检测时间戳行 [HH:MM:SS.mmm]
            const timestampMatch = line.match(/^\[(\d{2}:\d{2}:\d{2}\.\d{3})\]\s*(.+)$/);
            
            if (timestampMatch) {
                // 时间戳行，作为子节点
                outline.push({
                    level: currentLevel + 1,
                    text: timestampMatch[2].trim(),
                    timestamp: timestampMatch[1],
                    hasTimestamp: true
                });
            } else {
                // 标题行，判断层级
                // 检查下一行是否有时间戳，如果有则当前是标题
                const nextLine = lines[index + 1];
                const nextHasTimestamp = nextLine && /^\[(\d{2}:\d{2}:\d{2}\.\d{3})\]/.test(nextLine.trim());
                
                if (nextHasTimestamp) {
                    // 这是一个标题行
                    // 通过缩进或内容判断层级
                    // 简单规则：顶层标题（无缩进），二级标题，三级标题
                    const indent = line.search(/\S/); // 前导空格数
                    
                    if (indent === 0 && outline.length === 0) {
                        currentLevel = 1; // 第一个顶层标题
                    } else if (indent === 0) {
                        // 判断是否是新的顶层部分
                        const prevItem = outline[outline.length - 1];
                        if (prevItem && prevItem.level === 1) {
                            currentLevel = 1;
                        } else {
                            currentLevel = Math.max(1, currentLevel);
                        }
                    } else {
                        // 根据上下文推断层级
                        currentLevel = Math.floor(indent / 2) + 1;
                        currentLevel = Math.min(currentLevel, 4); // 最大4级
                    }
                    
                    outline.push({
                        level: currentLevel,
                        text: line,
                        timestamp: null,
                        hasTimestamp: false
                    });
                } else {
                    // 可能是独立的标题（没有时间戳子项）
                    // 根据前后关系判断
                    const prevItem = outline.length > 0 ? outline[outline.length - 1] : null;
                    
                    if (!prevItem) {
                        currentLevel = 1;
                    } else if (prevItem.hasTimestamp) {
                        // 前一个是时间戳项，当前应该是同级或上级标题
                        currentLevel = prevItem.level - 1;
                    } else {
                        // 前一个是标题，当前可能是子标题
                        currentLevel = prevItem.level + 1;
                    }
                    
                    currentLevel = Math.max(1, Math.min(currentLevel, 4));
                    
                    outline.push({
                        level: currentLevel,
                        text: line,
                        timestamp: null,
                        hasTimestamp: false
                    });
                }
            }
        });
        
        console.log('纯文本解析完成，节点数:', outline.length);
        return outline;
    }
    
    // 格式化知识导图内容
    function formatMindMapContent(content) {
        console.log('===== 格式化知识导图（课程大纲）=====');
        
        // 检查空数据
        if (!content || content.trim() === '') {
            console.log('课程大纲数据为空');
            return '<div class="empty-message"><p>暂未生成，请查看其他视频</p></div>';
        }
        
        // 检查失败数据
        if (content.includes('该模型生成失败') || content.includes('生成失败')) {
            console.log('课程大纲生成失败');
            return '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
        }
        
        console.log('原始知识导图内容（前500字符）:', content.substring(0, 500));
        
        // 解析课程大纲
        const outline = parseCourseOutline(content);
        
        if (outline.length === 0) {
            console.log('解析结果为空，使用原格式');
            return '<div class="empty-message"><p>暂未生成，请查看其他视频</p></div>';
        }
        
        // 生成层级HTML
        return generateOutlineHTML(outline);
    }
    
    // 生成层级HTML结构
    function generateOutlineHTML(outline) {
        console.log('===== 生成层级HTML =====');
        
        if (!outline || outline.length === 0) {
            return '<div class="empty-message"><p>无课程大纲内容</p></div>';
        }
        
        let html = '<div class="outline-tree-markdown">';
        
        // 第一个节点：中心节点（#）作为全文标题
        const centerNode = outline.find(item => item.level === 1);
        if (centerNode) {
            html += `<div class="outline-center-title">${centerNode.text}</div>`;
        }
        
        // 章节和小节计数器
        let chapterNumber = 0;  // 第一层级（章节）计数器
        let sectionCounters = {}; // 第二层级（小节）计数器，key为章节号
        
        // 处理其他层级节点
        outline.forEach((item, index) => {
            const level = item.level;
            
            console.log(`节点${index}: level=${level}, text=${item.text.substring(0, 30)}`);
            
            // 跳过已处理的中心节点（第一个level=1的节点）
            if (level === 1 && item === centerNode) {
                return;
            }
            
            // 添加节点内容
            if (item.hasTimestamp) {
                // 有时间戳的节点 - 添加点击跳转功能
                const seconds = timestampToSeconds(item.timestamp);
                html += `<div class="outline-item outline-timestamp-item outline-indent-${level}" data-time="${seconds}">`;
                html += `<span class="outline-time">${item.timestamp}</span>`;
                html += `<span class="outline-text">${item.text}</span>`;
                html += '</div>';
            } else {
                // 标题节点
                // level 1 = # 中心节点（已单独处理）
                // level 2 = ## 第一层级（章节：第一章、第二章...）
                // level 3 = ### 第二层级（小节：1.1、1.2、2.1、2.2...）
                // level 4+ = 更深层级（依次缩进）
                
                if (level === 2) {
                    // 第一层级：检测是否已有章节号或者是附录
                    const existingChapterMatch = item.text.match(/^(第[一二三四五六七八九十百]+章)\s*(.*)$/);
                    const isAppendix = item.text.match(/^附录[：:]/);
                    
                    let chapterLabel, chapterText;
                    
                    if (isAppendix) {
                        // 附录：不添加章节号，直接显示原文
                        chapterLabel = '';
                        chapterText = item.text;
                        console.log(`附录内容: ${chapterText}`);
                    } else if (existingChapterMatch) {
                        // 内容中已有章节号，提取出来显示
                        chapterLabel = existingChapterMatch[1];
                        chapterText = existingChapterMatch[2] || '';
                        console.log(`提取原有章节号: ${chapterLabel}`);
                        chapterNumber++;
                        sectionCounters[chapterNumber] = 0;
                    } else {
                        // 没有章节号，自动生成
                        chapterNumber++;
                        chapterLabel = `第${numberToChinese(chapterNumber)}章`;
                        chapterText = item.text;
                        sectionCounters[chapterNumber] = 0;
                        console.log(`自动生成章节号: ${chapterLabel} - ${chapterText}`);
                    }
                    
                    html += `<div class="outline-item outline-first-level">`;
                    if (chapterLabel) {
                        html += `<span class="outline-chapter-number">${chapterLabel}</span>`;
                    }
                    html += `<span class="outline-chapter-text">${chapterText}</span>`;
                    html += `</div>`;
                } else if (level === 3) {
                    // 第二层级：检测是否已有小节号
                    const existingSectionMatch = item.text.match(/^(\d+\.\d+)\s*(.*)$/);
                    
                    let sectionLabel, sectionText;
                    if (existingSectionMatch) {
                        // 内容中已有小节号，提取并使用
                        sectionLabel = existingSectionMatch[1];
                        sectionText = existingSectionMatch[2] || '';
                        console.log(`提取原有小节号: ${sectionLabel}`);
                    } else {
                        // 没有小节号，自动生成
                        if (!sectionCounters[chapterNumber]) {
                            sectionCounters[chapterNumber] = 0;
                        }
                        sectionCounters[chapterNumber]++;
                        sectionLabel = `${chapterNumber}.${sectionCounters[chapterNumber]}`;
                        sectionText = item.text;
                        console.log(`自动生成小节号: ${sectionLabel} - ${sectionText}`);
                    }
                    
                    html += `<div class="outline-item outline-second-level outline-indent-${level}">`;
                    html += `<span class="outline-section-number">${sectionLabel}</span>`;
                    html += `<span class="outline-section-text">${sectionText}</span>`;
                    html += `</div>`;
                } else if (level >= 4) {
                    // 更深层级：依次缩进
                    html += `<div class="outline-item outline-deeper-level outline-indent-${level}">${item.text}</div>`;
                }
            }
        });
        
        html += '</div>';
        
        console.log('HTML生成完成');
        return html;
    }
    
    // 数字转中文
    function numberToChinese(num) {
        const chineseNumbers = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九', '十'];
        
        if (num <= 10) {
            return chineseNumbers[num];
        } else if (num < 20) {
            return '十' + chineseNumbers[num - 10];
        } else if (num < 100) {
            const tens = Math.floor(num / 10);
            const ones = num % 10;
            return chineseNumbers[tens] + '十' + (ones > 0 ? chineseNumbers[ones] : '');
        } else {
            return num.toString(); // 超过100就用阿拉伯数字
        }
    }
    
    // 将原来的树状结构解析函数作为备用
    function parseOldMindMapTree(content) {
        
        // 在每个节点标记前插入换行符（除了第一个）
        processedContent = processedContent.replace(/([^\n])\s*(\[中心主题\])/g, '$1\n$2');
        processedContent = processedContent.replace(/([^\n])\s*(└──\s*\[主要分支\])/g, '$1\n$2');
        processedContent = processedContent.replace(/([^\n])\s*(├──\s*\[主要分支\])/g, '$1\n$2');
        
        // 处理次级分支：需要保留它们的父节点结构
        // 方法：在树状符号（└── ├──）+ [次级分支] 前换行，但要识别缩进级别
        processedContent = processedContent.replace(/\s+(└──\s*\[次级分支\])/g, '\n    $1');
        processedContent = processedContent.replace(/\s+(├──\s*\[次级分支\])/g, '\n    $1');
        
        // 处理更深层级的次级分支（带 │ 的）
        processedContent = processedContent.replace(/\s+(│\s*└──\s*\[次级分支\])/g, '\n        $1');
        processedContent = processedContent.replace(/\s+(│\s*├──\s*\[次级分支\])/g, '\n        $1');
        processedContent = processedContent.replace(/\s+(│\s*│\s*└──\s*\[次级分支\])/g, '\n            $1');
        processedContent = processedContent.replace(/\s+(│\s*│\s*├──\s*\[次级分支\])/g, '\n            $1');
        
        console.log('预处理后的内容（前800字符）:', processedContent.substring(0, 800));
        
        const lines = processedContent.split(/\n+/).filter(line => line.trim());
        
        console.log('拆分后的行数:', lines.length);
        lines.slice(0, 10).forEach((line, idx) => {
            console.log(`行${idx}:`, line);
        });
        
        // 解析树状结构
        const tree = parseMindMapTree(lines);
        
        // 生成HTML
        const html = generateMindMapHTML(tree);
        
        return html;
    }
    
    // 解析思维导图树状结构
    function parseMindMapTree(lines) {
        console.log('===== 开始解析知识导图 =====');
        console.log('总行数:', lines.length);
        
        const root = { children: [], level: -1, type: 'root' };
        const stack = [root];
        
        lines.forEach((line, index) => {
            // 跳过空行
            if (!line.trim()) {
                console.log(`行${index}: 空行，跳过`);
                return;
            }
            
            console.log(`\n--- 行${index} ---`);
            console.log('原始内容:', JSON.stringify(line));
            
            // 清理行内容，移除树状字符但保留缩进信息
            const originalLine = line;
            
            // 计算实际缩进级别（通过空格数）
            const leadingSpaces = line.match(/^(\s*)/)[1].length;
            const level = Math.floor(leadingSpaces / 4);
            console.log('前导空格数:', leadingSpaces, '=> 层级:', level);
            
            // 移除树状字符（└ ├ │ ─）和多余空格
            let cleanText = line.replace(/^[\s└├│─]+/, '').trim();
            console.log('清理后文本:', cleanText);
            
            // 提取节点类型
            let nodeType = 'secondary';
            if (cleanText.includes('[中心主题]')) {
                nodeType = 'center';
                cleanText = cleanText.replace(/\[中心主题]\s*/, '');
            } else if (cleanText.includes('[主要分支]')) {
                nodeType = 'primary';
                cleanText = cleanText.replace(/\[主要分支]\s*/, '');
            } else if (cleanText.includes('[次级分支]')) {
                nodeType = 'secondary';
                cleanText = cleanText.replace(/\[次级分支]\s*/, '');
            }
            console.log('节点类型:', nodeType);
            
            // 提取主要文本和括号内的详细信息
            const mainMatch = cleanText.match(/^([^(（]+)/);
            const detailMatch = cleanText.match(/[（(]([^）)]+)[）)]/g);
            
            const mainText = mainMatch ? mainMatch[1].trim() : cleanText;
            const details = detailMatch ? detailMatch.map(d => d.replace(/[（(）)]/g, '').trim()) : [];
            console.log('主文本:', mainText);
            console.log('详细信息:', details);
            
            const node = {
                type: nodeType,
                text: mainText,
                details: details,
                children: [],
                level: level
            };
            
            // 找到正确的父节点：回退到level小于当前节点的最近节点
            console.log('当前栈深度:', stack.length);
            console.log('栈顶层级:', stack[stack.length - 1].level);
            
            while (stack.length > 1 && stack[stack.length - 1].level >= level) {
                const popped = stack.pop();
                console.log('弹出节点，层级:', popped.level);
            }
            
            // 将当前节点添加到父节点的子节点列表
            if (stack.length > 0) {
                const parent = stack[stack.length - 1];
                parent.children.push(node);
                console.log('添加到父节点，父节点类型:', parent.type, '父节点层级:', parent.level);
            }
            
            // 将当前节点压入栈
            stack.push(node);
            console.log('当前节点入栈');
        });
        
        console.log('\n===== 解析完成 =====');
        console.log('根节点子节点数:', root.children.length);
        console.log('树结构:', JSON.stringify(root.children, null, 2));
        
        return root.children;
    }
    
    // 生成思维导图HTML
    function generateMindMapHTML(nodes, depth = 0) {
        if (!nodes || nodes.length === 0) return '';
        
        let html = '';
        
        nodes.forEach((node, index) => {
            // 真正有内容的子节点：过滤掉空的details和空的children
            const validDetails = node.details.filter(d => d && d.trim());
            const validChildren = node.children.filter(c => c && (c.text || c.children.length > 0));
            const hasChildren = validDetails.length > 0 || validChildren.length > 0;
            
            // 默认展开规则：
            // - 中心主题：展开（显示主要分支）
            // - 主要分支及以下：全部折叠
            let isCollapsed = false;
            if (node.type === 'primary' || node.type === 'secondary' || node.type === 'detail') {
                isCollapsed = hasChildren;  // 只要有子节点就折叠
            }
            
            const collapsedClass = isCollapsed ? 'collapsed' : '';
            
            html += `<li class="${collapsedClass}">`;
            
            // 添加切换图标：只有真正有子节点时才显示可点击的图标
            let toggleIcon;
            if (hasChildren) {
                toggleIcon = `<span class="toggle-icon">${isCollapsed ? '+' : '−'}</span>`;
            } else {
                toggleIcon = `<span class="toggle-icon" style="visibility:hidden;">•</span>`;
            }
            
            html += `<span class="mindmap-node node-${node.type} ${hasChildren ? '' : 'no-children'}">`;
            html += toggleIcon + node.text;
            html += `</span>`;
            
            // 只有在真正有子节点时才添加ul
            if (hasChildren) {
                html += '<ul>';
                
                // 添加有效的详细信息作为子节点
                validDetails.forEach(detail => {
                    html += `<li><span class="mindmap-node node-detail no-children"><span class="toggle-icon" style="visibility:hidden;">•</span>${detail}</span></li>`;
                });
                
                // 递归添加有效的子分支
                if (validChildren.length > 0) {
                    html += generateMindMapHTML(validChildren, depth + 1);
                }
                
                html += '</ul>';
            }
            
            html += '</li>';
        });
        
        return html;
    }
    
    // 设置知识导图的点击事件（折叠/展开）
    function setupMindMapToggle() {
        const mindmapNodes = document.querySelectorAll('.mindmap-node:not(.no-children)');
        
        mindmapNodes.forEach(node => {
            node.addEventListener('click', function(e) {
                e.stopPropagation();
                
                // 获取父li元素
                const parentLi = this.parentElement;
                
                // 检查是否有子ul
                const childUl = parentLi.querySelector(':scope > ul');
                if (!childUl) return;
                
                // 切换折叠状态
                parentLi.classList.toggle('collapsed');
                
                // 更新图标
                const toggleIcon = this.querySelector('.toggle-icon');
                if (toggleIcon) {
                    toggleIcon.textContent = parentLi.classList.contains('collapsed') ? '+' : '−';
                }
            });
        });
    }
    
    // 设置时间轴点击事件（视频跳转）
    function setupTimelineClick() {
        const timelineItems = document.querySelectorAll('.timeline-item[data-time]');
        
        console.log('设置时间轴点击事件，找到', timelineItems.length, '个时间点');
        
        timelineItems.forEach((item, index) => {
            const seconds = parseInt(item.dataset.time);
            console.log(`时间点${index + 1}: ${seconds}秒`);
            
            item.style.cursor = 'pointer';
            
            item.addEventListener('click', function(e) {
                e.stopPropagation();
                
                if (!videoPlayer || !videoPlayer.src) {
                    console.warn('视频播放器未加载或没有视频源');
                    alert('视频未加载，无法跳转');
                    return;
                }
                
                console.log(`点击时间轴，跳转到: ${seconds}秒`);
                
                // 跳转视频到指定时间
                videoPlayer.currentTime = seconds;
                
                // 自动播放视频
                videoPlayer.play().catch(err => {
                    console.warn('自动播放失败（可能需要用户交互）:', err);
                });
                
                // 视觉反馈：高亮当前点击的时间点
                timelineItems.forEach(ti => ti.classList.remove('timeline-active'));
                this.classList.add('timeline-active');
                
                // 提示用户
                const timeDisplay = this.querySelector('.timeline-time').textContent;
                console.log(`已跳转到: ${timeDisplay}`);
            });
            
            // 鼠标悬停效果
            item.addEventListener('mouseenter', function() {
                this.style.transform = 'translateX(8px)';
            });
            
            item.addEventListener('mouseleave', function() {
                this.style.transform = 'translateX(5px)';
            });
        });
    }
    
    // 设置课程大纲时间戳点击事件（视频跳转）
    function setupOutlineTimestampClick() {
        // 支持旧版和新版选择器
        const timestampNodes = document.querySelectorAll('.outline-timestamp[data-time], .outline-timestamp-item[data-time]');
        
        console.log('设置课程大纲时间戳点击事件，找到', timestampNodes.length, '个时间点');
        
        timestampNodes.forEach((node, index) => {
            const seconds = parseInt(node.dataset.time);
            console.log(`大纲时间点${index + 1}: ${seconds}秒`);
            
            node.addEventListener('click', function(e) {
                e.stopPropagation();
                
                if (!videoPlayer || !videoPlayer.src) {
                    console.warn('视频播放器未加载或没有视频源');
                    alert('视频未加载，无法跳转');
                    return;
                }
                
                console.log(`点击大纲时间戳，跳转到: ${seconds}秒`);
                
                // 跳转视频到指定时间
                videoPlayer.currentTime = seconds;
                
                // 自动播放视频
                videoPlayer.play().catch(err => {
                    console.warn('自动播放失败（可能需要用户交互）:', err);
                });
                
                // 视觉反馈：高亮当前点击的时间戳
                timestampNodes.forEach(tn => tn.classList.remove('outline-active'));
                this.classList.add('outline-active');
                
                // 提示用户
                const timeDisplay = this.querySelector('.outline-time').textContent;
                console.log(`已跳转到: ${timeDisplay}`);
            });
        });
    }
    
    function handleAiTabClick(e) {
        if (e.target.classList.contains('tab-main')) {
            document.querySelectorAll('.tab-main').forEach(t => t.classList.remove('active'));
            e.target.classList.add('active');
            const themeName = THEMES[currentThemeIndex];
            const modelName = e.target.dataset.model;
            const courseData = externalData[currentCourseIndex];
            const content = courseData?.themes[themeName]?.[modelName] || '';
            
            console.log('切换AI模型标签页:', modelName, '当前主题:', themeName);
            
            // 根据主题类型选择不同的格式化方式
            if (themeName === '术语说明') {
                console.log('应用术语说明格式化');
                aiContentDisplay.innerHTML = formatTerminologyContent(content, themeName);
            } else if (themeName === '课程大纲') {
                console.log('应用课程大纲格式化（知识导图）');
                const html = formatMindMapContent(content);
                aiContentDisplay.innerHTML = html;
                // 绑定时间戳点击事件（如果有）
                setTimeout(() => setupOutlineTimestampClick(), 0);
            } else if (themeName === '内容要点') {
                console.log('应用内容要点格式化（时间轴）');
                aiContentDisplay.innerHTML = formatOutlineContent(content);
                // 绑定时间轴点击事件
                setTimeout(() => setupTimelineClick(), 0);
            } else if (themeName === '标签') {
                console.log('应用标签格式化');
                aiContentDisplay.innerHTML = formatTagsContent(content);
            } else if (themeName === '课程特色') {
                console.log('应用课程特色格式化');
                aiContentDisplay.innerHTML = formatFeaturesContent(content);
            } else if (themeName === '学习收益') {
                console.log('应用学习收益格式化');
                aiContentDisplay.innerHTML = formatBenefitsContent(content);
            } else if (themeName === '机会策演') {
                console.log('应用机会策演格式化');
                aiContentDisplay.innerHTML = formatOpportunityContent(content);
            } else {
                console.log('使用纯文本显示');
                // 默认处理（内容简介）
                if (!content || content.trim() === '') {
                    aiContentDisplay.innerHTML = '<div class="empty-message"><p>无相关内容</p></div>';
                } else if (content.includes('该模型生成失败') || content.includes('生成失败')) {
                    aiContentDisplay.innerHTML = '<div class="error-message"><p>该模型生成失败，请知晓</p></div>';
                } else {
                    aiContentDisplay.textContent = content;
                }
            }
        }
    }

    function handleSaveAndNext() {
        const evalData = allData[currentUser][currentCourseIndex].themes[currentThemeIndex];
        const selectedRadio = document.querySelector('input[name="model-choice"]:checked');
        
        if (!selectedRadio) {
            alert('请先选择一个评估模型或"均不符合要求"！');
            return;
        }
        
        evalData.selection = selectedRadio.value;
        evalData.comment = commentTextarea.value;
        evalData.evaluated = true;
        
        // 保存到本地存储
        saveToLocalStorage();

        let nextThemeIndex = allData[currentUser][currentCourseIndex].themes.findIndex(t => !t.evaluated);
        if (nextThemeIndex !== -1) {
            currentThemeIndex = nextThemeIndex;
        } else {
            alert(`课程 ${COURSES[currentCourseIndex]} 的所有主题已评估完毕!`);
        }
        renderMiddlePanel();
        renderRightPanel();
        updateFooterButtons();
    }
    
    // --- 导出Excel功能 ---
    function exportEvaluationResults() {
        console.log('===== 开始导出Excel =====');
        console.log('当前用户:', currentUser);
        console.log('课程数量:', COURSES.length);
        
        try {
            // 创建工作簿
            const wb = XLSX.utils.book_new();
            
            // 准备数据：每个主题一个工作表
            THEMES.forEach((themeName, themeIndex) => {
                console.log(`处理主题: ${themeName}`);
                
                // 表头（添加评估人字段）
                const headers = ['课程名称', '评估人', '评估结果', '评估意见'];
                
                // 数据行
                const rows = COURSES.map((courseName, courseIndex) => {
                    const evalData = allData[currentUser][courseIndex].themes[themeIndex];
                    return [
                        courseName,
                        currentUser,  // 评估人姓名
                        evalData.selection || '未评估',
                        evalData.comment || ''
                    ];
                });
                
                // 合并表头和数据
                const wsData = [headers, ...rows];
                
                // 创建工作表
                const ws = XLSX.utils.aoa_to_sheet(wsData);
                
                // 设置列宽
                ws['!cols'] = [
                    { wch: 40 },  // 课程名称
                    { wch: 15 },  // 评估人
                    { wch: 20 },  // 评估结果
                    { wch: 60 }   // 评估意见
                ];
                
                // 添加到工作簿
                XLSX.utils.book_append_sheet(wb, ws, themeName);
                
                console.log(`${themeName} 工作表已创建，包含 ${rows.length} 行数据`);
            });
            
            // 生成文件名：评估结果_用户名_日期时间.xlsx
            const now = new Date();
            const dateStr = now.toLocaleDateString('zh-CN').replace(/\//g, '-');
            const timeStr = now.toLocaleTimeString('zh-CN', { hour12: false }).replace(/:/g, '-');
            const fileName = `评估结果_${currentUser}_${dateStr}_${timeStr}.xlsx`;
            
            console.log('生成文件名:', fileName);
            
            // 导出文件
            XLSX.writeFile(wb, fileName);
            
            console.log('===== Excel导出成功 =====');
            alert(`导出成功！\n\n文件名: ${fileName}\n评估人: ${currentUser}\n课程数: ${COURSES.length}\n主题数: ${THEMES.length}`);
            
        } catch (error) {
            console.error('导出Excel失败:', error);
            alert(`导出失败: ${error.message}`);
        }
    }

    // --- Setup ---
    function setup() {
        excelImporter.addEventListener('change', handleExcelImport);
        
        // 清除数据按钮
        clearStorageBtn.addEventListener('click', () => {
            if (confirm('确定要清除所有保存的评估数据吗？\n此操作不可恢复！\n\n提示：如需保留数据，请先导出Excel。')) {
                clearLocalStorage();
                COURSES = [];
                externalData = [];
                allData = {};
                currentUser = 'tang';
                currentCourseIndex = 0;
                currentThemeIndex = 0;
                alert('所有数据已清除！\n请重新导入Excel文件开始评估。');
                location.reload(); // 刷新页面
            }
        });

        // 渲染用户列表
        function renderUserList() {
            userList.innerHTML = USERS.map(u => 
                `<li data-user="${u}" class="${u === currentUser ? 'active' : ''}">${u}</li>`
            ).join('');
        }
        
        renderUserList();
        
        // 用户下拉菜单切换
        userDropdownBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            userList.classList.toggle('show');
            userDropdownBtn.classList.toggle('active');
        });
        
        // 点击页面其他地方关闭下拉菜单
        document.addEventListener('click', (e) => {
            if (!e.target.closest('.user-switch')) {
                userList.classList.remove('show');
                userDropdownBtn.classList.remove('active');
            }
        });
        
        // 用户切换
        userList.addEventListener('click', (e) => {
            if (e.target.tagName === 'LI' && e.target.dataset.user !== currentUser) {
                currentUser = e.target.dataset.user;
                userDisplay.textContent = `切换用户: ${currentUser}`;
                currentCourseIndex = 0;
                currentThemeIndex = 0;
                saveToLocalStorage(); // 切换用户时保存
                userList.classList.remove('show');
                userDropdownBtn.classList.remove('active');
                renderUserList(); // 重新渲染列表以更新active状态
                renderAll();
            }
        });

        courseNavContainer.addEventListener('click', (e) => {
            if (e.target.tagName === 'BUTTON') {
                const clickedCourseIndex = parseInt(e.target.dataset.courseIndex);
                console.log('===== 切换课程 =====');
                console.log('点击的课程索引:', clickedCourseIndex);
                console.log('当前课程索引:', currentCourseIndex);
                console.log('课程名称:', COURSES[clickedCourseIndex]);
                
                if (clickedCourseIndex === currentCourseIndex) return;
                currentCourseIndex = clickedCourseIndex;
                currentThemeIndex = 0;
                saveToLocalStorage(); // 切换课程时保存
                renderAll();
            }
        });

        middlePanelNav.addEventListener('click', (e) => {
            const button = e.target.closest('button');
            if (button && !button.disabled) {
                const clickedThemeIndex = parseInt(button.dataset.themeIndex);
                if (clickedThemeIndex === currentThemeIndex) return;
                currentThemeIndex = clickedThemeIndex;
                saveToLocalStorage(); // 切换主题时保存
                renderMiddlePanel();
                renderRightPanel();
            }
        });

        aiTabsContainer.addEventListener('click', handleAiTabClick);
        saveAndNextThemeButton.addEventListener('click', handleSaveAndNext);

        saveSectionButton.addEventListener('click', () => {
            alert(`课程 ${COURSES[currentCourseIndex]} 已评估完成!`);
            saveToLocalStorage(); // 完成课程时保存
            const nextCourseIndex = allData[currentUser].findIndex(course => !course.themes.every(t => t.evaluated));
            if (nextCourseIndex !== -1) {
                currentCourseIndex = nextCourseIndex;
                currentThemeIndex = 0;
                renderAll();
            } else {
                alert('所有课程均已评估完成!');
                renderCourseNav(); 
            }
        });
        
        exportExcelButton.addEventListener('click', () => {
            if (COURSES.length === 0) {
                alert('没有可导出的数据，请先导入Excel文件。');
                return;
            }
            
            // 检查当前用户是否完成了所有评估
            const allEvaluated = allData[currentUser].every(course => 
                course.themes.every(t => t.evaluated)
            );
            
            if (!allEvaluated) {
                const proceed = confirm('警告：当前用户还有未完成的评估！\n\n是否仍要导出当前进度？');
                if (!proceed) return;
            }
            
            exportEvaluationResults();
        });
        
        // 页面加载时尝试恢复数据
        const hasRestoredData = loadFromLocalStorage();
        if (hasRestoredData) {
            renderAll();
        } else {
            renderAll();
        }
    }

    setup();
});