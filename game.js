// Game state variables
let vocabularyList = [];
let currentTaskIndex = 0;
let gameScore = 0;
let gameTimer = 60;
let timerInterval = null;
let gameState = 'setup'; // 'setup', 'playing', 'paused', 'gameover'
let wrongWords = [];

// Canvas and game objects
let canvas = null;
let ctx = null;
let miner = null;
let hook = null;
let nuggets = [];
let currentTask = null;

// Default vocabulary list
const defaultVocabulary = [
    { en: 'apple', ch: '苹果', gotWrong: false },
    { en: 'banana', ch: '香蕉', gotWrong: false },
    { en: 'orange', ch: '橙子', gotWrong: false },
    { en: 'grape', ch: '葡萄', gotWrong: false },
    { en: 'cat', ch: '猫', gotWrong: false },
    { en: 'dog', ch: '狗', gotWrong: false },
    { en: 'bird', ch: '鸟', gotWrong: false },
    { en: 'fish', ch: '鱼', gotWrong: false }
];

// DOM elements
const setupScreen = document.getElementById('setupScreen');
const gameScreen = document.getElementById('gameScreen');
const gameOverScreen = document.getElementById('gameOverScreen');
const englishWordsTextarea = document.getElementById('englishWords');
const chineseWordsTextarea = document.getElementById('chineseWords');
const validationMessage = document.getElementById('validationMessage');
const startGameBtn = document.getElementById('startGameBtn');
const importBtn = document.getElementById('importBtn');
const fileInput = document.getElementById('fileInput');

// Initialize the application
document.addEventListener('DOMContentLoaded', function() {
    initializeSetupScreen();
    setupEventListeners();
});

function initializeSetupScreen() {
    // Load default vocabulary
    loadDefaultVocabulary();
    validateInputs();
}

function loadDefaultVocabulary() {
    const englishWords = defaultVocabulary.map(item => item.en).join('\n');
    const chineseWords = defaultVocabulary.map(item => item.ch).join('\n');

    englishWordsTextarea.value = englishWords;
    chineseWordsTextarea.value = chineseWords;
}

function setupEventListeners() {
    // Text area validation
    englishWordsTextarea.addEventListener('input', validateInputs);
    chineseWordsTextarea.addEventListener('input', validateInputs);

    // Start game button
    startGameBtn.addEventListener('click', startGame);

    // Excel import functionality
    importBtn.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', handleFileImport);

    // Game over screen buttons
    document.getElementById('playAgainBtn').addEventListener('click', restartGame);
    document.getElementById('returnHomeBtn').addEventListener('click', returnToSetup);

    // Game control buttons
    document.getElementById('pauseBtn').addEventListener('click', togglePause);
    document.getElementById('endGameBtn').addEventListener('click', endGameByUser);
}

function validateInputs() {
    const englishText = englishWordsTextarea.value.trim();
    const chineseText = chineseWordsTextarea.value.trim();

    if (!englishText || !chineseText) {
        showValidationMessage('请输入英文单词和中文词义', 'error');
        startGameBtn.disabled = true;
        return;
    }

    const englishLines = englishText.split('\n').filter(line => line.trim());
    const chineseLines = chineseText.split('\n').filter(line => line.trim());

    if (englishLines.length === 0 || chineseLines.length === 0) {
        showValidationMessage('请确保两个列表都不为空', 'error');
        startGameBtn.disabled = true;
        return;
    }

    if (englishLines.length !== chineseLines.length) {
        showValidationMessage(`中英文列表行数不匹配 (英文: ${englishLines.length}, 中文: ${chineseLines.length})`, 'error');
        startGameBtn.disabled = true;
        return;
    }

    if (englishLines.length < 3) {
        showValidationMessage('至少需要3个词汇对才能开始游戏', 'error');
        startGameBtn.disabled = true;
        return;
    }

    // Validation passed
    showValidationMessage(`准备就绪！共 ${englishLines.length} 个词汇对`, 'success');
    startGameBtn.disabled = false;
}

function showValidationMessage(message, type) {
    validationMessage.textContent = message;
    validationMessage.className = type === 'success' ? 'validation-message success' : 'validation-message';
}

function handleFileImport(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            let data;
            if (file.name.endsWith('.csv')) {
                // Parse CSV
                data = parseCSV(e.target.result);
            } else if (file.name.endsWith('.xlsx')) {
                // Parse Excel
                const workbook = XLSX.read(e.target.result, { type: 'binary' });
                const sheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[sheetName];
                data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
            } else {
                throw new Error('不支持的文件格式');
            }

            if (!data || data.length === 0) {
                throw new Error('文件为空或格式不正确');
            }

            // Process data
            const englishWords = [];
            const chineseWords = [];

            for (let i = 0; i < data.length; i++) {
                const row = data[i];
                if (row.length >= 2 && row[0] && row[1]) {
                    englishWords.push(row[0].toString().trim());
                    chineseWords.push(row[1].toString().trim());
                }
            }

            if (englishWords.length === 0) {
                throw new Error('文件中没有找到有效的词汇对');
            }

            // Update text areas
            englishWordsTextarea.value = englishWords.join('\n');
            chineseWordsTextarea.value = chineseWords.join('\n');

            // Validate
            validateInputs();

            showTemporaryMessage('导入成功！', 'success');

        } catch (error) {
            showTemporaryMessage(`导入失败：${error.message}`, 'error');
        }
    };

    if (file.name.endsWith('.csv')) {
        reader.readAsText(file);
    } else {
        reader.readAsBinaryString(file);
    }

    // Clear file input
    fileInput.value = '';
}

function parseCSV(text) {
    const lines = text.split('\n');
    const result = [];

    for (let line of lines) {
        if (line.trim()) {
            const columns = line.split(',').map(col => col.trim().replace(/^["']|["']$/g, ''));
            if (columns.length >= 2) {
                result.push(columns);
            }
        }
    }

    return result;
}

function showTemporaryMessage(message, type) {
    const tempMessage = document.createElement('div');
    tempMessage.className = `validation-message ${type === 'success' ? 'success' : ''}`;
    tempMessage.textContent = message;
    tempMessage.style.position = 'fixed';
    tempMessage.style.top = '20px';
    tempMessage.style.left = '50%';
    tempMessage.style.transform = 'translateX(-50%)';
    tempMessage.style.zIndex = '1000';
    tempMessage.style.maxWidth = '400px';

    document.body.appendChild(tempMessage);

    setTimeout(() => {
        if (tempMessage.parentNode) {
            tempMessage.parentNode.removeChild(tempMessage);
        }
    }, 3000);
}

function startGame() {
    // Parse vocabulary from text areas
    const englishText = englishWordsTextarea.value.trim();
    const chineseText = chineseWordsTextarea.value.trim();

    const englishLines = englishText.split('\n').filter(line => line.trim());
    const chineseLines = chineseText.split('\n').filter(line => line.trim());

    // Create vocabulary list
    vocabularyList = [];
    for (let i = 0; i < englishLines.length; i++) {
        vocabularyList.push({
            en: englishLines[i].trim(),
            ch: chineseLines[i].trim(),
            gotWrong: false
        });
    }

    // Shuffle vocabulary list
    vocabularyList = shuffleArray(vocabularyList);

    // Initialize game state
    currentTaskIndex = 0;
    gameScore = 0;
    gameTimer = 60;
    wrongWords = [];
    gameState = 'playing';

    // Switch to game screen
    switchScreen('game');

    // Initialize game canvas
    initializeGame();
}

function shuffleArray(array) {
    const shuffled = [...array];
    for (let i = shuffled.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [shuffled[i], shuffled[j]] = [shuffled[j], shuffled[i]];
    }
    return shuffled;
}

function switchScreen(screenName) {
    // Hide all screens
    setupScreen.classList.remove('active');
    gameScreen.classList.remove('active');
    gameOverScreen.classList.remove('active');

    // Show target screen
    switch (screenName) {
        case 'setup':
            setupScreen.classList.add('active');
            break;
        case 'game':
            gameScreen.classList.add('active');
            break;
        case 'gameover':
            gameOverScreen.classList.add('active');
            break;
    }
}

function restartGame() {
    startGame();
}

function returnToSetup() {
    switchScreen('setup');
    gameState = 'setup';

    // Clear timer if running
    if (timerInterval) {
        clearInterval(timerInterval);
        timerInterval = null;
    }
}

function togglePause() {
    const pauseBtn = document.getElementById('pauseBtn');

    if (gameState === 'playing') {
        // Pause the game
        gameState = 'paused';
        pauseBtn.textContent = '继续';

        // Pause timer
        if (timerInterval) {
            clearInterval(timerInterval);
            timerInterval = null;
        }

        // Show pause overlay
        showPauseOverlay();
    } else if (gameState === 'paused') {
        // Resume the game
        gameState = 'playing';
        pauseBtn.textContent = '暂停';

        // Resume timer
        startGameTimer();

        // Hide pause overlay
        hidePauseOverlay();
    }
}

function endGameByUser() {
    endGame();
}

function showPauseOverlay() {
    const overlay = document.createElement('div');
    overlay.id = 'pauseOverlay';
    overlay.style.cssText = `
        position: fixed;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        background: rgba(0,0,0,0.8);
        color: white;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 3rem;
        font-weight: bold;
        z-index: 1000;
        text-shadow: 2px 2px 4px rgba(0,0,0,0.5);
    `;
    overlay.textContent = '游戏已暂停';
    document.body.appendChild(overlay);
}

function hidePauseOverlay() {
    const overlay = document.getElementById('pauseOverlay');
    if (overlay) {
        overlay.remove();
    }
}

// Game Screen Implementation
function initializeGame() {
    // Get canvas and context
    canvas = document.getElementById('gameCanvas');
    ctx = canvas.getContext('2d');

    // Set up game event listeners
    canvas.addEventListener('click', handleCanvasClick);
    document.addEventListener('keydown', handleKeyDown);

    // Initialize first task
    startNewTurn();

    // Start game timer
    startGameTimer();

    // Update status bar
    updateStatusBar();
}

function startGameTimer() {
    if (timerInterval) {
        clearInterval(timerInterval);
    }

    timerInterval = setInterval(() => {
        gameTimer--;
        updateStatusBar();

        if (gameTimer <= 0) {
            endGame();
        }
    }, 1000);
}

function updateStatusBar() {
    document.getElementById('score').textContent = gameScore;
    document.getElementById('timer').textContent = gameTimer;
    document.getElementById('progress').textContent = `${currentTaskIndex + 1} / ${vocabularyList.length}`;
}

function startNewTurn() {
    if (currentTaskIndex >= vocabularyList.length) {
        // All tasks completed
        endGame();
        return;
    }

    currentTask = vocabularyList[currentTaskIndex];

    // Update prompt area
    document.getElementById('currentPrompt').textContent = `请抓取: ${currentTask.ch}`;

    // 只在第一次调用时生成nuggets
    if (currentTaskIndex === 0) {
        generateNuggets();
    }

    // Initialize miner and hook
    initializeMiner();

    // Draw initial game state
    drawGame();
}

function generateNuggets() {
    nuggets = [];

    // 计算钩子的摆动范围，确保单词分布在这个范围内
    const minerX = canvas.width / 2;
    const swingRange = Math.PI / 3; // 60度
    const maxHookLength = canvas.height - 50 - 50; // 最大钩子长度

    // 计算钩子能触达的水平范围
    const maxSwingDistance = Math.sin(swingRange) * maxHookLength;
    const leftBound = minerX - maxSwingDistance;
    const rightBound = minerX + maxSwingDistance;

    // 确保边界在画布内
    const minX = Math.max(60, leftBound);
    const maxX = Math.min(canvas.width - 160, rightBound);

    // 一次性生成所有单词的nuggets，分布在钩子能触达的范围内
    for (let i = 0; i < vocabularyList.length; i++) {
        let nugget;
        let attempts = 0;

        do {
            nugget = {
                x: Math.random() * (maxX - minX) + minX,
                y: Math.random() * 200 + 400, // 在地下范围分布
                width: 100,
                height: 40,
                word: vocabularyList[i].en,
                isCorrect: false, // 初始都设为false，在抓取时动态判断
                color: '#C0C0C0', // 统一颜色
                vocabularyIndex: i // 记录对应的词汇表索引
            };
            attempts++;
        } while (attempts < 50 && isOverlapping(nugget));

        nuggets.push(nugget);
    }
}

function isOverlapping(newNugget) {
    for (let nugget of nuggets) {
        if (newNugget.x < nugget.x + nugget.width + 20 &&
            newNugget.x + newNugget.width + 20 > nugget.x &&
            newNugget.y < nugget.y + nugget.height + 20 &&
            newNugget.y + newNugget.height + 20 > nugget.y) {
            return true;
        }
    }
    return false;
}

function initializeMiner() {
    miner = {
        x: canvas.width / 2,
        y: 50,
        width: 60,
        height: 60
    };

    hook = {
        x: miner.x,
        y: miner.y + miner.height,
        angle: 0,
        length: 20,
        isExtending: false,
        isRetracting: false,
        speed: 3,
        maxLength: canvas.height - miner.y - 50,
        swingSpeed: 0.00262, // 再变慢3倍 (0.00785 / 3 ≈ 0.00262)
        swingRange: Math.PI / 3, // 60 degrees
        caughtNugget: null
    };
}

function drawGame() {
    // Clear canvas
    ctx.clearRect(0, 0, canvas.width, canvas.height);

    // Draw background
    drawBackground();

    // Draw miner
    drawMiner();

    // Draw hook
    drawHook();

    // Draw nuggets
    drawNuggets();
}

function drawBackground() {
    // Sky
    const gradient = ctx.createLinearGradient(0, 0, 0, canvas.height * 0.3);
    gradient.addColorStop(0, '#87CEEB');
    gradient.addColorStop(1, '#DEB887');
    ctx.fillStyle = gradient;
    ctx.fillRect(0, 0, canvas.width, canvas.height * 0.3);

    // Underground
    const groundGradient = ctx.createLinearGradient(0, canvas.height * 0.3, 0, canvas.height);
    groundGradient.addColorStop(0, '#DEB887');
    groundGradient.addColorStop(1, '#8B4513');
    ctx.fillStyle = groundGradient;
    ctx.fillRect(0, canvas.height * 0.3, canvas.width, canvas.height * 0.7);

    // Ground line
    ctx.strokeStyle = '#654321';
    ctx.lineWidth = 3;
    ctx.beginPath();
    ctx.moveTo(0, canvas.height * 0.3);
    ctx.lineTo(canvas.width, canvas.height * 0.3);
    ctx.stroke();
}

function drawMiner() {
    ctx.save();
    ctx.translate(miner.x, miner.y);

    // Miner body (simple rectangle)
    ctx.fillStyle = '#8B4513';
    ctx.fillRect(-miner.width/2, 0, miner.width, miner.height);

    // Miner hat
    ctx.fillStyle = '#FFD700';
    ctx.fillRect(-miner.width/2 - 5, -10, miner.width + 10, 15);

    // Miner face
    ctx.fillStyle = '#FFDBAC';
    ctx.fillRect(-miner.width/2 + 10, 10, miner.width - 20, miner.height - 20);

    ctx.restore();
}

function drawHook() {
    const hookEndX = miner.x + Math.sin(hook.angle) * hook.length;
    const hookEndY = hook.y + hook.length;

    // Draw hook line
    ctx.strokeStyle = '#666';
    ctx.lineWidth = 4;
    ctx.beginPath();
    ctx.moveTo(miner.x, hook.y);
    ctx.lineTo(hookEndX, hookEndY);
    ctx.stroke();

    // Draw hook claw
    ctx.fillStyle = '#333';
    ctx.beginPath();
    ctx.arc(hookEndX, hookEndY, 8, 0, Math.PI * 2);
    ctx.fill();

    // Draw caught nugget if any
    if (hook.caughtNugget) {
        drawNugget(hook.caughtNugget, hookEndX - hook.caughtNugget.width/2, hookEndY - hook.caughtNugget.height/2);
    }
}

function drawNuggets() {
    for (let nugget of nuggets) {
        if (nugget !== hook.caughtNugget) {
            drawNugget(nugget, nugget.x, nugget.y);
        }
    }
}

function drawNugget(nugget, x, y) {
    // Draw nugget background
    ctx.fillStyle = nugget.color;
    ctx.fillRect(x, y, nugget.width, nugget.height);

    // Draw nugget border
    ctx.strokeStyle = '#000';
    ctx.lineWidth = 2;
    ctx.strokeRect(x, y, nugget.width, nugget.height);

    // Draw word text
    ctx.fillStyle = '#000';
    ctx.font = 'bold 14px Arial';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(nugget.word, x + nugget.width/2, y + nugget.height/2);
}

function handleCanvasClick() {
    if (!hook.isExtending && !hook.isRetracting) {
        extendHook();
    }
}

function handleKeyDown(event) {
    if (event.key === 'ArrowDown' && !hook.isExtending && !hook.isRetracting) {
        extendHook();
    }
}

function extendHook() {
    hook.isExtending = true;
    hook.isRetracting = false;
}

function updateGame() {
    if (gameState !== 'playing') return;

    // Update hook swing when not extending/retracting
    if (!hook.isExtending && !hook.isRetracting) {
        hook.angle = Math.sin(Date.now() * hook.swingSpeed) * hook.swingRange;
    }

    // Update hook extension/retraction
    if (hook.isExtending) {
        hook.length += hook.speed;

        // Check collision with nuggets
        const hookEndX = miner.x + Math.sin(hook.angle) * hook.length;
        const hookEndY = hook.y + hook.length;

        for (let nugget of nuggets) {
            if (nugget !== hook.caughtNugget &&
                hookEndX >= nugget.x && hookEndX <= nugget.x + nugget.width &&
                hookEndY >= nugget.y && hookEndY <= nugget.y + nugget.height) {

                // Caught a nugget
                hook.caughtNugget = nugget;
                hook.isExtending = false;
                hook.isRetracting = true;
                break;
            }
        }

        // Check if hook reached maximum length
        if (hook.length >= hook.maxLength) {
            hook.isExtending = false;
            hook.isRetracting = true;
        }
    }

    if (hook.isRetracting) {
        const retractionSpeed = hook.caughtNugget ? hook.speed * 0.5 : hook.speed * 2;
        hook.length -= retractionSpeed;

        if (hook.length <= 20) {
            // Hook fully retracted
            hook.length = 20;
            hook.isRetracting = false;

            if (hook.caughtNugget) {
                handleNuggetCaught(hook.caughtNugget);
                hook.caughtNugget = null;
            }
        }
    }

    drawGame();
}

function handleNuggetCaught(nugget) {
    // 动态判断是否抓对了
    const isCorrect = nugget.word === currentTask.en;

    if (isCorrect) {
        // Correct answer
        gameScore += 100;
        showFeedback('Correct! +100', 'success');

        // 从nuggets中移除这个单词
        const index = nuggets.indexOf(nugget);
        if (index > -1) {
            nuggets.splice(index, 1);
        }

        // Move to next task
        currentTaskIndex++;
        setTimeout(() => {
            startNewTurn();
        }, 1000);
    } else {
        // Wrong answer - 不扣分，只记录错词
        currentTask.gotWrong = true;
        showFeedback('Wrong! Try again', 'error');

        // Record wrong word for review
        if (!wrongWords.some(w => w.en === currentTask.en)) {
            wrongWords.push({
                en: currentTask.en,
                ch: currentTask.ch
            });
        }

        // 不需要重新生成nuggets，继续游戏
    }

    updateStatusBar();
}

function showFeedback(message, type) {
    const feedback = document.createElement('div');
    feedback.textContent = message;
    feedback.style.position = 'absolute';
    feedback.style.top = '50%';
    feedback.style.left = '50%';
    feedback.style.transform = 'translate(-50%, -50%)';
    feedback.style.fontSize = '2rem';
    feedback.style.fontWeight = 'bold';
    feedback.style.color = type === 'success' ? '#28a745' : '#dc3545';
    feedback.style.textShadow = '2px 2px 4px rgba(0,0,0,0.5)';
    feedback.style.zIndex = '1000';
    feedback.style.pointerEvents = 'none';

    document.body.appendChild(feedback);

    setTimeout(() => {
        if (feedback.parentNode) {
            feedback.parentNode.removeChild(feedback);
        }
    }, 1000);
}

function endGame() {
    gameState = 'gameover';

    // Clear timer
    if (timerInterval) {
        clearInterval(timerInterval);
        timerInterval = null;
    }

    // Show game over screen
    displayGameOverScreen();
    switchScreen('gameover');
}

function displayGameOverScreen() {
    document.getElementById('finalScore').textContent = gameScore;

    const wrongWordsList = document.getElementById('wrongWordsList');
    wrongWordsList.innerHTML = '';

    if (wrongWords.length === 0) {
        wrongWordsList.innerHTML = '<div style="text-align: center; color: #ffd700;">恭喜你，全部正确！</div>';
    } else {
        for (let word of wrongWords) {
            const wordItem = document.createElement('div');
            wordItem.className = 'wrong-word-item';
            wordItem.innerHTML = `
                <span>${word.en}</span>
                <span>${word.ch}</span>
            `;
            wrongWordsList.appendChild(wordItem);
        }
    }
}

// Start game loop
setInterval(updateGame, 16); // ~60 FPS