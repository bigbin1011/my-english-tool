// 儲存資料的鍵值
const DB_KEY = 'vocab_data';

// DOM Elements
const pages = {
    home: document.getElementById('home-screen'),
    units: document.getElementById('units-screen'),
    study: document.getElementById('study-screen'),
    quiz: document.getElementById('quiz-screen'),
    loader: document.getElementById('loader')
};

const elems = {
    importSection: document.getElementById('import-section'),
    startSection: document.getElementById('start-section'),
    btnStart: document.getElementById('btn-start-learning'),
    header: document.getElementById('header'),
    pageTitle: document.getElementById('page-title'),
    backBtn: document.getElementById('back-btn'),
    unitsContainer: document.getElementById('units-container'),
    loaderText: document.getElementById('loader-text')
};

// Quiz 狀態
let quizCards = [];
let quizIndex = 0;
let quizScore = 0;

// 狀態管理
let vocabDB = [];  // 解析後的單字資料庫
let currentUnit = null; // 當前選擇的單元
let studyCards = []; // 正在學習的單字陣列
let currentCardIndex = 0; // 當前卡片索引

// 初始化
async function init() {
    setupEventListeners();
    await checkExistingData();
    registerServiceWorker();
}

// 註冊 Service Worker
function registerServiceWorker() {
    if ('serviceWorker' in navigator) {
        navigator.serviceWorker.register('./sw.js')
            .then(() => console.log('Service Worker 已註冊'))
            .catch(err => console.log('Service Worker 註冊失敗', err));
    }
}

// 設置事件監聽
function setupEventListeners() {
    document.getElementById('excel-upload').addEventListener('change', handleExcelUpload);
    document.getElementById('excel-reupload').addEventListener('change', handleExcelUpload);
    elems.btnStart.addEventListener('click', showUnitsScreen);
    elems.backBtn.addEventListener('click', handleBack);
    
    document.getElementById('btn-prev').addEventListener('click', () => navigateCard(-1));
    document.getElementById('btn-next').addEventListener('click', () => navigateCard(1));
    
    // 綁定測驗模式選擇按鈕
    document.querySelectorAll('.btn-quiz-mode').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const mode = parseInt(e.target.getAttribute('data-mode'));
            startQuiz(mode);
        });
    });
    
    document.getElementById('btn-finish-quiz').addEventListener('click', () => {
        document.getElementById('quiz-result').classList.add('hidden');
        navigateTo('study', `學習：${currentUnit}`, true);
    });
}

// 檢查是否已有轉換過的資料庫
async function checkExistingData() {
    try {
        const data = await idbKeyval.get(DB_KEY);
        if (data && data.length > 0) {
            vocabDB = data;
            elems.importSection.classList.add('hidden');
            elems.startSection.classList.remove('hidden');
        }
    } catch (e) {
        console.error('讀取 IndexedDB 失敗:', e);
    }
}

// 顯示特定畫面
function navigateTo(pageId, title = '', showBack = false) {
    // 隱藏所有畫面
    Object.values(pages).forEach(p => p.classList.add('hidden'));
    
    if(pageId === 'loader') {
        pages.loader.classList.remove('hidden');
        elems.header.classList.add('hidden');
        return;
    }

    pages[pageId].classList.remove('hidden');
    
    // 更新 Header
    if(pageId === 'home') {
        elems.header.classList.add('hidden');
    } else {
        elems.header.classList.remove('hidden');
        elems.pageTitle.textContent = title;
        if(showBack) {
            elems.backBtn.classList.remove('hidden');
        } else {
            elems.backBtn.classList.add('hidden');
        }
    }
}

// 處理返回按鈕
function handleBack() {
    if (!pages.quiz.classList.contains('hidden')) {
        navigateTo('study', `學習：${currentUnit}`, true);
    } else if (!pages.study.classList.contains('hidden')) {
        showUnitsScreen();
    } else if (!pages.units.classList.contains('hidden')) {
        navigateTo('home');
    }
}

// 處理 Excel 上傳
async function handleExcelUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    navigateTo('loader');
    elems.loaderText.textContent = '讀取 Excel 檔案中...';

    try {
        const data = await readExcel(file);
        if (data.length === 0) throw new Error('找不到單字資料，請確認欄位名稱。');

        const processedData = [];
        
        for (let i = 0; i < data.length; i++) {
            const row = data[i];
            // 嘗試取得單字 (Word)、中文 (Chinese)、單元 (Unit) 欄位
            const word = row['單字'] || row['Word'] || row['word'];
            const meaning = row['中文'] || row['Meaning'] || row['translation'] || row['解釋'];
            const unit = row['單元'] || row['Unit'] || row['unit'] || '預設單元';

            if (word) {
                elems.loaderText.textContent = `正在處理單字: ${word} (${i+1}/${data.length})`;
                // 抓取合適的圖片
                const imageBase64 = await fetchImageAsBase64(word);
                
                processedData.push({
                    id: Math.random().toString(36).substr(2, 9),
                    word: word.toString().trim(),
                    meaning: meaning ? meaning.toString().trim() : '',
                    unit: unit.toString().trim(),
                    image: imageBase64
                });
            }
        }

        // 存入 IndexedDB
        elems.loaderText.textContent = '正在儲存單字庫...';
        await idbKeyval.set(DB_KEY, processedData);
        vocabDB = processedData;

        // 重置 input
        e.target.value = '';

        // 完成後顯示單元列表
        showUnitsScreen();

    } catch (error) {
        alert('處理 Excel 時發生錯誤: ' + error.message);
        checkExistingData().then(() => navigateTo('home'));
    }
}

// 讀取 Excel 檔案 (使用 promise)
function readExcel(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, {type: 'array'});
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                const json = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
                resolve(json);
            } catch (error) {
                reject(error);
            }
        };
        reader.onerror = reject;
        reader.readAsArrayBuffer(file);
    });
}

// 從 Wikimedia Commons 取得插圖/繪本風格圖片
async function fetchImageAsBase64(word) {
    try {
        // 利用 Wikimedia Commons 加上 clipart 關鍵字搜尋，以取得偏可愛小學生風格插圖
        const url = `https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrsearch=${encodeURIComponent(word + ' clipart')}&gsrnamespace=6&gsrlimit=1&prop=imageinfo&iiprop=url&iiurlwidth=400&format=json&origin=*`;
        
        const res = await fetch(url);
        const data = await res.json();
        
        if (data.query && data.query.pages) {
            const pages = data.query.pages;
            const pageId = Object.keys(pages)[0];
            // 嘗試抓取縮圖 thumburl，若沒有再抓原圖 url
            const imageUrl = pages[pageId].imageinfo[0].thumburl || pages[pageId].imageinfo[0].url;
            
            const imgRes = await fetch(imageUrl);
            const blob = await imgRes.blob();
            
            return new Promise((resolve) => {
                const reader = new FileReader();
                reader.onloadend = () => resolve(reader.result);
                reader.onerror = () => resolve(null);
                reader.readAsDataURL(blob);
            });
        }
    } catch (error) {
        console.warn(`Commons clipart 尋找失敗:`, error);
    }
    
    // 如果找不到 clipart，退回找一般維基百科縮圖
    try {
        const fallBackRes = await fetch(`https://en.wikipedia.org/api/rest_v1/page/summary/${encodeURIComponent(word)}`);
        const fallbackData = await fallBackRes.json();
        if (fallbackData.thumbnail && fallbackData.thumbnail.source) {
            const imgRes = await fetch(fallbackData.thumbnail.source);
            const blob = await imgRes.blob();
            return new Promise((resolve) => {
                const reader = new FileReader();
                reader.onloadend = () => resolve(reader.result);
                reader.onerror = () => resolve(null);
                reader.readAsDataURL(blob);
            });
        }
    } catch (e) {
        console.warn(`Wiki summary 找尋失敗:`, e);
    }
    
    return null;
}

// 顯示單元選擇頁面
function showUnitsScreen() {
    if (vocabDB.length === 0) return navigateTo('home');

    // 群組化單元
    const unitsMap = {};
    vocabDB.forEach(item => {
        if (!unitsMap[item.unit]) unitsMap[item.unit] = 0;
        unitsMap[item.unit]++;
    });

    elems.unitsContainer.innerHTML = '';

    Object.keys(unitsMap).sort().forEach((unitName, index) => {
        const count = unitsMap[unitName];
        
        // 隨機產生一個 icon 作為單元視覺 (如果沒有定義的話)
        const icons = ['📚', '⭐', '🔥', '🚀', '🧠', '✏️'];
        const icon = icons[index % icons.length];

        const card = document.createElement('div');
        card.className = 'unit-card';
        card.innerHTML = `
            <div class="unit-icon">${icon}</div>
            <div class="unit-title">${unitName}</div>
            <div class="text-sm mt-2">${count} 個單字</div>
        `;
        card.onclick = () => startStudyUnit(unitName);
        elems.unitsContainer.appendChild(card);
    });

    navigateTo('units', '選擇單元', true);
}

// 開始學習某個單元
function startStudyUnit(unitName) {
    currentUnit = unitName;
    studyCards = vocabDB.filter(item => item.unit === unitName);
    currentCardIndex = 0;
    
    navigateTo('study', `學習：${unitName}`, true);
    renderCard();
}

// 渲染單字卡
function renderCard() {
    if (studyCards.length === 0) return;
    
    const cardData = studyCards[currentCardIndex];
    const container = document.getElementById('flashcard-container');
    
    // 生成圖片區塊
    let imageHtml = `<div class="card-img-placeholder">📝</div>`; // 預設 icon
    if (cardData.image) {
        imageHtml = `<div class="card-img-placeholder"><img src="${cardData.image}" alt="${cardData.word}" style="border-radius: 20px;"></div>`;
    }

    container.innerHTML = `
        <div class="flashcard" onclick="this.classList.toggle('is-flipped')">
            <div class="flashcard-face">
                ${imageHtml}
                <div class="word-text">${cardData.word}</div>
                <button class="play-audio-btn" onclick="event.stopPropagation(); playAudio('${cardData.word.replace(/'/g, "\\'")}')">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polygon points="11 5 6 9 2 9 2 15 6 15 11 19 11 5"></polygon><path d="M19.07 4.93a10 10 0 0 1 0 14.14M15.54 8.46a5 5 0 0 1 0 7.07"></path></svg>
                </button>
            </div>
            <div class="flashcard-face flashcard-back">
                <div class="meaning-text">${cardData.meaning}</div>
            </div>
        </div>
    `;

    document.getElementById('card-counter').textContent = `${currentCardIndex + 1} / ${studyCards.length}`;

    // 取消自動發音，需由使用者手動點擊
}

// 切換卡片
function navigateCard(direction) {
    const newIndex = currentCardIndex + direction;
    if (newIndex >= 0 && newIndex < studyCards.length) {
        currentCardIndex = newIndex;
        
        // 加上簡易動畫
        const container = document.getElementById('flashcard-container');
        container.style.opacity = '0';
        container.style.transform = `translateX(${direction > 0 ? '20px' : '-20px'})`;
        
        setTimeout(() => {
            renderCard();
            container.style.opacity = '1';
            container.style.transform = 'translateX(0)';
        }, 150);
    }
}

// 取得偏好的女聲語音
function getFemaleVoice() {
    const voices = window.speechSynthesis.getVoices();
    // 常見的女聲名稱
    const femaleNames = ['samantha', 'zira', 'karen', 'tessa', 'victoria', 'google uk english female', 'google us english female'];
    
    const enVoices = voices.filter(v => v.lang.startsWith('en'));
    
    for (let name of femaleNames) {
        const found = enVoices.find(v => v.name.toLowerCase().includes(name));
        if (found) return found;
    }
    
    const anyFemale = enVoices.find(v => v.name.toLowerCase().includes('female'));
    if (anyFemale) return anyFemale;
    
    return enVoices[0] || voices[0];
}

// 播放發音
function playAudio(text) {
    if ('speechSynthesis' in window) {
        window.speechSynthesis.cancel();
        
        const utterance = new SpeechSynthesisUtterance(text);
        
        const voice = getFemaleVoice();
        if (voice) {
            utterance.voice = voice;
        } else {
            utterance.lang = 'en-US';
        }
        
        utterance.rate = 0.9;
        window.speechSynthesis.speak(utterance);
    } else {
        alert("您的瀏覽器不支援語音播放功能");
    }
}

// ================= QUIZ LOGIC =================

let currentQuizType = 1; // 1: Translation, 2: Listening, 3: Cloze
let chosenQuizMode = 0; // 0 = Random/Mixed

function startQuiz(mode) {
    chosenQuizMode = mode;
    if(studyCards.length < 4) {
        alert('這個單元的單字少於 4 個，無法進行測驗！請至少準備 4 個單字。');
        return;
    }
    quizCards = [...studyCards].sort(() => 0.5 - Math.random());
    quizIndex = 0;
    quizScore = 0;
    document.getElementById('quiz-result').classList.add('hidden');
    
    navigateTo('quiz', `測驗：${currentUnit}`, true);
    renderQuizQuestion();
}

function renderQuizQuestion() {
    const questionObj = quizCards[quizIndex];
    document.getElementById('quiz-counter').textContent = `題數: ${quizIndex + 1} / ${quizCards.length}`;
    
    // 依據使用者選擇決定測驗模式，0的話就是隨機
    if (chosenQuizMode === 0) {
        currentQuizType = Math.floor(Math.random() * 3) + 1;
    } else {
        currentQuizType = chosenQuizMode;
    }
    
    const qText = document.getElementById('quiz-question');
    const playBtn = document.getElementById('quiz-play-btn');
    const clozeContainer = document.getElementById('quiz-cloze-container');
    const optionsContainer = document.getElementById('quiz-options');
    const clozeHint = document.getElementById('quiz-cloze-hint');
    const clozeInput = document.getElementById('quiz-cloze-input');
    
    qText.classList.remove('hidden');
    playBtn.classList.add('hidden');
    clozeContainer.classList.add('hidden');
    optionsContainer.innerHTML = '';
    optionsContainer.classList.remove('hidden');
    
    playBtn.onclick = null;
    
    if (currentQuizType === 1) {
        // Mode 1: 翻譯選擇 (看英文，選中文)
        qText.textContent = questionObj.word;
        const options = generateOptions(questionObj.meaning, true);
        options.forEach(opt => {
            const btn = document.createElement('button');
            btn.className = 'quiz-option-btn';
            btn.textContent = opt;
            btn.onclick = () => handleQuizAnswer(btn, opt === questionObj.meaning);
            optionsContainer.appendChild(btn);
        });
    } else if (currentQuizType === 2) {
        // Mode 2: 聽力選擇 (聽發音，選英文)
        qText.textContent = "🎧 聽音辨字";
        playBtn.classList.remove('hidden');
        playBtn.onclick = () => playAudio(questionObj.word);
        playAudio(questionObj.word); // 測驗自動發音一次
        
        const options = generateOptions(questionObj.word, false);
        options.forEach(opt => {
            const btn = document.createElement('button');
            btn.className = 'quiz-option-btn';
            btn.textContent = opt;
            btn.onclick = () => handleQuizAnswer(btn, opt === questionObj.word);
            optionsContainer.appendChild(btn);
        });
    } else if (currentQuizType === 3) {
        // Mode 3: 拼字測驗 (看中文+聽音，輸入英文單字)
        qText.textContent = "📝 拼字測驗";
        playBtn.classList.remove('hidden');
        playBtn.onclick = () => playAudio(questionObj.word);
        playAudio(questionObj.word);
        
        optionsContainer.classList.add('hidden');
        clozeContainer.classList.remove('hidden');
        
        clozeHint.textContent = `提示: ${questionObj.meaning}  (${generateClozePlaceholder(questionObj.word)})`;
        clozeInput.value = '';
        clozeInput.style.borderColor = '';
        clozeInput.style.backgroundColor = '';
        
        // 自動 Focus
        setTimeout(() => clozeInput.focus(), 100);
        
        document.getElementById('btn-submit-cloze').onclick = () => {
            document.getElementById('btn-submit-cloze').disabled = true;
            const userAns = clozeInput.value.trim().toLowerCase();
            const correctAns = questionObj.word.toLowerCase();
            const isCorrect = userAns === correctAns;
            
            if (isCorrect) {
                clozeInput.style.borderColor = '#10b981';
                clozeInput.style.backgroundColor = '#d1fae5';
                quizScore++;
            } else {
                clozeInput.style.borderColor = '#ef4444';
                clozeInput.style.backgroundColor = '#fee2e2';
                clozeInput.value = correctAns;
            }
            
            setTimeout(() => {
                document.getElementById('btn-submit-cloze').disabled = false;
                quizIndex++;
                if (quizIndex < quizCards.length) {
                    renderQuizQuestion();
                } else {
                    showQuizResult();
                }
            }, 1500);
        };
        
        // 綁定 Enter 鍵
        clozeInput.onkeyup = (e) => {
            if(e.key === 'Enter') {
                document.getElementById('btn-submit-cloze').click();
            }
        };
    }
}

function generateOptions(correctAnswer, isChinese) {
    const options = [correctAnswer];
    let attempts = 0;
    while(options.length < Math.min(4, vocabDB.length) && attempts < 50) {
        const randomCard = vocabDB[Math.floor(Math.random() * vocabDB.length)];
        const opt = isChinese ? randomCard.meaning : randomCard.word;
        if(opt && !options.includes(opt)) {
            options.push(opt);
        }
        attempts++;
    }
    return options.sort(() => 0.5 - Math.random());
}

function generateClozePlaceholder(word) {
    let arr = word.split('');
    let numToHide = Math.max(1, Math.floor(arr.length / 2));
    while(numToHide > 0) {
        let idx = Math.floor(Math.random() * arr.length);
        if (arr[idx] !== '_' && arr[idx] !== ' ' && arr[idx] !== '-') {
            arr[idx] = '_';
            numToHide--;
        }
    }
    return arr.join(' ');
}

function handleQuizAnswer(btn, isCorrect) {
    // 阻止重複點擊
    const allBtns = document.querySelectorAll('.quiz-option-btn');
    allBtns.forEach(b => b.disabled = true);
    
    if (isCorrect) {
        btn.classList.add('correct');
        quizScore++;
    } else {
        btn.classList.add('wrong');
        // 標示正確答案
        const questionObj = quizCards[quizIndex];
        const correctText = currentQuizType === 1 ? questionObj.meaning : questionObj.word;
        allBtns.forEach(b => {
            if(b.textContent === correctText) {
                b.classList.add('correct');
            }
        });
    }
    
    setTimeout(() => {
        quizIndex++;
        if (quizIndex < quizCards.length) {
            renderQuizQuestion();
        } else {
            showQuizResult();
        }
    }, 1200);
}

function showQuizResult() {
    document.getElementById('quiz-score').textContent = `${Math.round((quizScore / quizCards.length) * 100)} 分 (${quizScore}/${quizCards.length})`;
    document.getElementById('quiz-result').classList.remove('hidden');
}

// 啟動應用程式
window.onload = init;
