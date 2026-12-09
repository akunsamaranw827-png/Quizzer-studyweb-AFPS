let quizData = [];
let currentIndex = 0;
let userAnswers = {};
let currentScreen = 'upload'; // 'upload', 'quiz', 'result'
let pendingRestoredState = null;

const moonSVG = '<path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/>';
const sunSVG = '<circle cx="12" cy="12" r="5"/><line x1="12" y1="1" x2="12" y2="3"/><line x1="12" y1="21" x2="12" y2="23"/><line x1="4.22" y1="4.22" x2="5.64" y2="5.64"/><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"/><line x1="1" y1="12" x2="3" y2="12"/><line x1="21" y1="12" x2="23" y2="12"/><line x1="4.22" y1="19.78" x2="5.64" y2="18.36"/><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"/>';

function applyTheme(theme) {
    const selected = theme === 'dark' ? 'dark' : 'light';
    document.body.setAttribute('data-theme', selected);
    const icon = document.getElementById('themeIcon');
    if (icon) icon.innerHTML = selected === 'dark' ? sunSVG : moonSVG;
}

window.addEventListener('DOMContentLoaded', () => {
    const savedTheme = localStorage.getItem('studyweb_theme');
    const systemDark = window.matchMedia &&
        window.matchMedia('(prefers-color-scheme: dark)').matches;
    applyTheme(savedTheme || (systemDark ? 'dark' : 'light'));

    const savedState = localStorage.getItem('studyweb_afps_state');
    if (savedState) {
        try {
            const state = JSON.parse(savedState);
            if (state && Array.isArray(state.quizData) && state.quizData.length > 0) {
                pendingRestoredState = state;
                if (state.currentScreen === 'quiz' || state.currentScreen === 'result') {
                    document.getElementById('resumeModal').classList.add('active');
                    return;
                }
            }
        } catch (e) {
            console.error("Gagal memuat sesi tersimpan:", e);
            localStorage.removeItem('studyweb_afps_state');
        }
    }
});

function resumeSavedSession() {
    document.getElementById('resumeModal').classList.remove('active');
    if (pendingRestoredState) {
        quizData = pendingRestoredState.quizData || [];
        currentIndex = pendingRestoredState.currentIndex || 0;
        userAnswers = pendingRestoredState.userAnswers || {};
        currentScreen = pendingRestoredState.currentScreen || 'upload';

        if (currentScreen === 'quiz') {
            switchScreen('screen-quiz');
            renderQuestion();
        } else if (currentScreen === 'result') {
            switchScreen('screen-result');
            showResult();
        } else {
            switchScreen('screen-upload');
        }
    }
}

function discardSavedSession() {
    document.getElementById('resumeModal').classList.remove('active');
    localStorage.removeItem('studyweb_afps_state');
    pendingRestoredState = null;
    resetQuiz();
}

function setAutosaveStatus(status) {
    const el = document.getElementById('autosaveIndicator');
    if (!el) return;
    if (status === 'saving') {
        el.textContent = 'Menyimpan...';
        el.style.color = 'var(--warning)';
    } else if (status === 'saved') {
        el.textContent = 'Tersimpan';
        el.style.color = 'var(--success)';
    } else if (status === 'error') {
        el.textContent = 'Gagal menyimpan';
        el.style.color = 'var(--error)';
    }
}

function saveStateToStorage() {
    setAutosaveStatus('saving');
    try {
        const state = {
            quizData,
            currentIndex,
            userAnswers,
            currentScreen
        };
        localStorage.setItem('studyweb_afps_state', JSON.stringify(state));
        setAutosaveStatus('saved');
    } catch (e) {
        console.error("LocalStorage error:", e);
        setAutosaveStatus('error');
    }
}

function toggleTheme() {
    const next = document.body.getAttribute('data-theme') === 'dark'
        ? 'light' : 'dark';
    localStorage.setItem('studyweb_theme', next);
    applyTheme(next);
    if (currentScreen === 'result') showResult();
}

window.addEventListener('storage', (event) => {
    if (event.key === 'studyweb_theme' && event.newValue) {
        applyTheme(event.newValue);
        if (currentScreen === 'result') showResult();
    }
});

function switchScreen(screenId) {
    currentScreen = screenId === 'screen-quiz' ? 'quiz' :
                    screenId === 'screen-result' ? 'result' : 'upload';
    document.querySelectorAll('.screen').forEach(s => s.classList.remove('active'));
    document.getElementById(screenId).classList.add('active');
}

function copyPrompt() {
    const promptEl = document.getElementById('aiPromptText');
    promptEl.select();
    promptEl.setSelectionRange(0, 99999);
    navigator.clipboard.writeText(promptEl.value).then(() => {
        const btnText = document.getElementById('copyBtnText');
        btnText.textContent = 'Tersalin!';
        setTimeout(() => { btnText.textContent = 'Salin Prompt'; }, 2000);
    });
}

function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(evt) {
        try {
            const data = new Uint8Array(evt.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheet = workbook.SheetNames[0];
            const rows = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheet], { defval: "" });

            parseQuizData(rows);
            
            document.getElementById('fileName').textContent = file.name;
            document.getElementById('totalQ').textContent = quizData.length;
            document.getElementById('fileInfoBox').style.display = 'flex';
            
            if (quizData.length > 0) {
                document.getElementById('startBtn').removeAttribute('disabled');
            } else {
                alert("Format kolom Excel tidak dikenali atau kosong. Pastikan header kolom sesuai standar Quizizz.");
            }
        } catch (err) {
            alert("Gagal membaca file Excel. Pastikan file valid (.xlsx / .xls).");
            console.error(err);
        }
    };
    reader.readAsArrayBuffer(file);
}

function parseQuizData(rows) {
    quizData = [];
    rows.forEach((row, idx) => {
        let qText = row['Question'] || row['Pertanyaan'] || row['Soal'] || row['question'] || '';
        let qType = (row['Question Type'] || row['Tipe Soal'] || row['type'] || 'MC').toLowerCase();
        
        if (!String(qText).trim()) return;

        let options = [];
        ['Option 1', 'Option 2', 'Option 3', 'Option 4', 'Option 5', 'Opsi 1', 'Opsi 2', 'Opsi 3', 'Opsi 4', 'Opsi 5'].forEach(optKey => {
            if (row[optKey] !== undefined && String(row[optKey]).trim() !== '') {
                options.push(String(row[optKey]).trim());
            }
        });

        quizData.push({
            id: idx + 1,
            text: String(qText).trim(),
            type: qType.includes('complex') || qType.includes('kompleks') ? 'complex' :
                  qType.includes('essay') || qType.includes('uraian') ? 'essay' :
                  qType.includes('table') || qType.includes('tabel') ? 'table' : 'mc',
            options: options,
            answer: String(row['Correct Answer'] || row['Jawaban Benar'] || row['answer'] || '').trim()
        });
    });
}

function isQuestionAnswered(index) {
    const ans = userAnswers[index];
    if (ans === undefined || ans === null) return false;
    if (Array.isArray(ans)) return ans.length > 0;
    return String(ans).trim() !== '';
}

function updateNavigationUI() {
    const navGrid = document.getElementById('navGrid');
    navGrid.innerHTML = '';
    let answeredTotal = 0;

    quizData.forEach((_, idx) => {
        const answered = isQuestionAnswered(idx);
        if (answered) answeredTotal++;

        const btn = document.createElement('button');
        btn.className = 'nav-num' + (answered ? ' answered' : '') + (idx === currentIndex ? ' active' : '');
        btn.textContent = idx + 1;
        btn.onclick = () => jumpToQuestion(idx);
        navGrid.appendChild(btn);
    });

    document.getElementById('answeredStatus').textContent = `Dikerjakan: ${answeredTotal} / ${quizData.length}`;
    document.getElementById('prevBtn').disabled = currentIndex === 0;
    document.getElementById('nextBtn').disabled = currentIndex === quizData.length - 1;
}

function jumpToQuestion(index) {
    currentIndex = index;
    saveStateToStorage();
    renderQuestion();
}

function startQuiz() {
    if (quizData.length === 0) return;
    currentIndex = 0;
    userAnswers = {};
    currentScreen = 'quiz';
    saveStateToStorage();
    switchScreen('screen-quiz');
    renderQuestion();
}

function renderQuestion() {
    const q = quizData[currentIndex];
    document.getElementById('qProgress').textContent = `Soal ${currentIndex + 1} dari ${quizData.length}`;
    document.getElementById('questionText').textContent = q.text;

    let typeBadgeText = 'Pilihan Ganda';
    if (q.type === 'complex') typeBadgeText = 'Pilihan Ganda Kompleks';
    else if (q.type === 'essay') typeBadgeText = 'Esai / Uraian';
    else if (q.type === 'table') typeBadgeText = 'Tabel Benar / Salah';
    document.getElementById('qTypeBadge').textContent = typeBadgeText;

    const container = document.getElementById('answerContainer');
    container.innerHTML = '';

    if (q.type === 'mc') {
        const list = document.createElement('div');
        list.className = 'options-list';
        q.options.forEach((opt) => {
            const isChecked = userAnswers[currentIndex] === opt;
            const label = document.createElement('label');
            label.className = 'option-item';

            const input = document.createElement('input');
            input.type = 'radio';
            input.name = 'mc_option';
            input.value = opt;
            input.checked = isChecked;
            input.addEventListener('change', () => {
                saveAnswer(opt);
            });

            const span = document.createElement('span');
            span.textContent = opt;

            label.appendChild(input);
            label.appendChild(span);
            list.appendChild(label);
        });
        container.appendChild(list);
    } 
    else if (q.type === 'complex') {
        const list = document.createElement('div');
        list.className = 'options-list';
        let currentAns = userAnswers[currentIndex] || [];
        if (!Array.isArray(currentAns)) currentAns = [currentAns];

        q.options.forEach((opt) => {
            const isChecked = currentAns.includes(opt);
            const label = document.createElement('label');
            label.className = 'option-item';

            const input = document.createElement('input');
            input.type = 'checkbox';
            input.value = opt;
            input.checked = isChecked;
            input.addEventListener('change', () => {
                saveComplexAnswer();
            });

            const span = document.createElement('span');
            span.textContent = opt;

            label.appendChild(input);
            label.appendChild(span);
            list.appendChild(label);
        });
        container.appendChild(list);
    }
    else if (q.type === 'essay') {
        const val = userAnswers[currentIndex] || '';
        const textarea = document.createElement('textarea');
        textarea.className = 'essay-input';
        textarea.placeholder = 'Ketik jawaban esai atau uraian kamu di sini...';
        textarea.value = val;
        textarea.addEventListener('input', (e) => {
            saveAnswer(e.target.value);
        });
        container.appendChild(textarea);
    }
    else if (q.type === 'table') {
        const currentVal = userAnswers[currentIndex] || '';
        const table = document.createElement('table');
        table.className = 'tf-table';

        const trHead = document.createElement('tr');
        trHead.innerHTML = '<th>Pernyataan</th><th>Benar</th><th>Salah</th>';
        table.appendChild(trHead);

        const trBody = document.createElement('tr');
        const tdText = document.createElement('td');
        tdText.textContent = q.text;
        
        const tdTrue = document.createElement('td');
        const radioTrue = document.createElement('input');
        radioTrue.type = 'radio';
        radioTrue.name = 'tf_opt';
        radioTrue.value = 'Benar';
        radioTrue.checked = (currentVal === 'Benar');
        radioTrue.addEventListener('change', () => saveAnswer('Benar'));
        tdTrue.appendChild(radioTrue);

        const tdFalse = document.createElement('td');
        const radioFalse = document.createElement('input');
        radioFalse.type = 'radio';
        radioFalse.name = 'tf_opt';
        radioFalse.value = 'Salah';
        radioFalse.checked = (currentVal === 'Salah');
        radioFalse.addEventListener('change', () => saveAnswer('Salah'));
        tdFalse.appendChild(radioFalse);

        trBody.appendChild(tdText);
        trBody.appendChild(tdTrue);
        trBody.appendChild(tdFalse);
        table.appendChild(trBody);

        container.appendChild(table);
    }

    updateNavigationUI();
}

function saveAnswer(val) {
    userAnswers[currentIndex] = val;
    saveStateToStorage();
    updateNavigationUI();
}

function saveComplexAnswer() {
    const checkboxes = document.querySelectorAll('#answerContainer input[type="checkbox"]:checked');
    let vals = Array.from(checkboxes).map(cb => cb.value);
    userAnswers[currentIndex] = vals;
    saveStateToStorage();
    updateNavigationUI();
}

function prevQuestion() {
    if (currentIndex > 0) {
        currentIndex--;
        saveStateToStorage();
        renderQuestion();
    }
}

function nextQuestion() {
    if (currentIndex < quizData.length - 1) {
        currentIndex++;
        saveStateToStorage();
        renderQuestion();
    }
}

function attemptSubmit() {
    let unansweredNumbers = [];
    quizData.forEach((_, idx) => {
        if (!isQuestionAnswered(idx)) {
            unansweredNumbers.push(idx + 1);
        }
    });

    if (unansweredNumbers.length > 0) {
        document.getElementById('unansweredText').innerHTML = 
            `Kamu baru mengerjakan <strong>${quizData.length - unansweredNumbers.length} dari ${quizData.length}</strong> soal.<br><br>` +
            `Masih ada <strong>${unansweredNumbers.length} soal</strong> yang belum dijawab (Nomor: <strong>${unansweredNumbers.join(', ')}</strong>). Apakah kamu yakin ingin mengumpulkan sekarang?`;
        document.getElementById('unansweredModal').classList.add('active');
    } else {
        confirmSubmit();
    }
}

function closeModal() {
    document.getElementById('unansweredModal').classList.remove('active');
}

function confirmSubmit() {
    closeModal();
    currentScreen = 'result';
    saveStateToStorage();
    showResult();
}

function copyAIPromptForEssay(questionText, referenceKey, userAnswer) {
    const promptText = `Bertindaklah sebagai guru yang adil dan teliti. Tolong periksa jawaban esai siswa berikut apakah substansinya sudah benar atau mendekati kunci jawaban.

Pertanyaan: "${questionText}"
Kunci Jawaban Acuan: "${referenceKey}"
Jawaban Siswa: "${userAnswer}"

Berikan jawabanmu dalam satu kata saja di awal: "BENAR" atau "SALAH", diikuti dengan sedikit penjelasan singkat mengapa jawaban tersebut benar atau salah.`;

    navigator.clipboard.writeText(promptText).then(() => {
        showStudyNotice("Prompt AI untuk esai berhasil disalin! Silakan tempel (paste) ke ChatGPT/Gemini untuk meminta validasi kebenarannya.");
    });
}

function showResult() {
    switchScreen('screen-result');

    let correctCount = 0;
    let pendingCount = 0;
    const reviewContainer = document.getElementById('reviewContainer');
    reviewContainer.innerHTML = '';

    const checkIcon = '<svg class="icon" style="width:16px;height:16px;" viewBox="0 0 24 24"><polyline points="20 6 9 17 4 12"/></svg>';
    const crossIcon = '<svg class="icon" style="width:16px;height:16px;" viewBox="0 0 24 24"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>';
    const warningIcon = '<svg class="icon" style="width:16px;height:16px;" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>';

    quizData.forEach((q, idx) => {
        let userAns = userAnswers[idx];
        let statusType = 'incorrect'; // 'correct', 'incorrect', 'pending'

        if (q.type === 'complex') {
            let userArr = Array.isArray(userAns) ? [...userAns].sort().map(s => String(s).trim().toLowerCase()) : [];
            let correctArr = q.answer.split(',').map(s => String(s).trim().toLowerCase()).sort();
            if (userArr.length === correctArr.length && userArr.every((val, i) => val === correctArr[i])) {
                statusType = 'correct';
            }
        } else if (q.type === 'essay') {
            let uStr = String(userAns || '').trim().toLowerCase();
            let cStr = String(q.answer || '').trim().toLowerCase();
            if (uStr !== '') {
                // Jika jawaban esai persis sama atau mengandung kunci jawaban excel
                if (cStr !== '' && (uStr === cStr || uStr.includes(cStr))) {
                    statusType = 'correct';
                } else {
                    // Jika berbeda, jadikan kuning (pending) alih-alih langsung salah
                    statusType = 'pending';
                }
            } else {
                statusType = 'incorrect'; // Kosong dianggap salah
            }
        } else {
            let uStr = String(userAns || '').trim().toLowerCase();
            let cStr = String(q.answer || '').trim().toLowerCase();
            if (uStr === cStr && cStr !== '') statusType = 'correct';
        }

        if (statusType === 'correct') correctCount++;
        else if (statusType === 'pending') pendingCount++;

        let displayUserAns = Array.isArray(userAns) 
            ? (userAns.length > 0 ? userAns.join(', ') : '(Tidak dijawab)') 
            : (userAns && String(userAns).trim() !== '' ? userAns : '(Tidak dijawab)');

        const reviewItem = document.createElement('div');
        reviewItem.className = 'review-item ' + statusType;

        const strongQ = document.createElement('strong');
        strongQ.textContent = `Soal ${idx + 1} (${q.type.toUpperCase()}) : ${q.text}`;
        reviewItem.appendChild(strongQ);

        const spanAns = document.createElement('span');
        spanAns.innerHTML = `Jawaban Kamu: <b>${escapeHtml(displayUserAns)}</b>`;
        reviewItem.appendChild(spanAns);

        if (statusType !== 'correct') {
            const spanKey = document.createElement('span');
            spanKey.innerHTML = `Kunci Acuan Excel: <b style="color: var(--warning);">${escapeHtml(q.answer || '(Tidak ada kunci)')}</b>`;
            reviewItem.appendChild(spanKey);
        }

        const bottomRow = document.createElement('div');
        bottomRow.style.display = 'flex';
        bottomRow.style.justifyContent = 'space-between';
        bottomRow.style.alignItems = 'center';
        bottomRow.style.marginTop = '4px';

        const spanStatus = document.createElement('span');
        spanStatus.className = 'review-status';
        if (statusType === 'correct') {
            spanStatus.style.color = 'var(--success)';
            spanStatus.innerHTML = checkIcon + ' Benar';
        } else if (statusType === 'pending') {
            spanStatus.style.color = 'var(--warning)';
            spanStatus.innerHTML = warningIcon + ' Menunggu Cek AI (Berbeda dengan Excel)';
        } else {
            spanStatus.style.color = 'var(--error)';
            spanStatus.innerHTML = crossIcon + ' Salah / Kosong';
        }
        bottomRow.appendChild(spanStatus);

        // Jika tipe soal esai dan status pending (berbeda dari excel), tampilkan tombol salin prompt AI
        if (q.type === 'essay' && statusType === 'pending') {
            const aiBtn = document.createElement('button');
            aiBtn.className = 'copy-btn';
            aiBtn.style.background = 'var(--card-bg)';
            aiBtn.style.fontSize = '0.75rem';
            aiBtn.innerHTML = '<svg class="icon" style="width:13px;height:13px;" viewBox="0 0 24 24"><path d="M12 2v4M12 18v4M4.93 4.93l2.83 2.83M16.24 16.24l2.83 2.83M2 12h4M18 12h4"/></svg> Salin Prompt AI';
            aiBtn.onclick = () => copyAIPromptForEssay(q.text, q.answer, displayUserAns);
            bottomRow.appendChild(aiBtn);
        }

        reviewItem.appendChild(bottomRow);
        reviewContainer.appendChild(reviewItem);
    });

    let totalScored = quizData.length - pendingCount;
    let rawScore = totalScored > 0 ? (correctCount / totalScored) * 100 : (quizData.length > 0 ? 0 : 100);
    let finalScore = Math.round(rawScore);

    document.getElementById('finalScoreVal').textContent = finalScore;
    document.getElementById('scoreDetailText').textContent = `Benar: ${correctCount} | Menunggu Cek AI: ${pendingCount} | Salah: ${quizData.length - correctCount - pendingCount}`;
    document.getElementById('statCorrect').textContent = correctCount;
    const wrongCount = quizData.length - correctCount - pendingCount;
    document.getElementById('statIncorrect').textContent = wrongCount;

    drawBarLineChart(correctCount, wrongCount);
    drawPieChart(correctCount, wrongCount);
}

function drawBarLineChart(correct, incorrect) {
    const canvas = document.getElementById('barLineCanvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx.clearRect(0, 0, canvas.width, canvas.height);

    const maxVal = Math.max(correct, incorrect, 5);
    const h = canvas.height;
    const barWidth = 65;
    const x1 = 100, x2 = 255;

    const y1 = h - 32 - (correct / maxVal) * 95;
    const y2 = h - 32 - (incorrect / maxVal) * 95;

    ctx.fillStyle = '#16a34a';
    ctx.fillRect(x1, y1, barWidth, h - 32 - y1);

    ctx.fillStyle = '#dc2626';
    ctx.fillRect(x2, y2, barWidth, h - 32 - y2);

    ctx.beginPath();
    ctx.moveTo(x1 + barWidth / 2, y1);
    ctx.lineTo(x2 + barWidth / 2, y2);
    ctx.strokeStyle = '#2563eb';
    ctx.lineWidth = 3;
    ctx.stroke();

    [{x: x1 + barWidth/2, y: y1}, {x: x2 + barWidth/2, y: y2}].forEach(pt => {
        ctx.beginPath();
        ctx.arc(pt.x, pt.y, 5, 0, Math.PI * 2);
        ctx.fillStyle = '#2563eb';
        ctx.fill();
    });

    ctx.fillStyle = getComputedStyle(document.body).getPropertyValue('--text-color');
    ctx.font = 'bold 12px sans-serif';
    ctx.fillText(`Benar (${correct})`, x1 + 6, h - 10);
    ctx.fillText(`Lainnya (${incorrect})`, x2 + 6, h - 10);
}

function drawPieChart(correct, incorrect) {
    const canvas = document.getElementById('pieCanvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx.clearRect(0, 0, canvas.width, canvas.height);

    const total = correct + incorrect;
    if (total === 0) return;

    const cx = 120, cy = 80, r = 60;
    let startAngle = 0;

    const data = [
        { val: correct, color: '#16a34a', label: `Benar (${correct} soal)` },
        { val: incorrect, color: '#dc2626', label: `Lainnya (${incorrect} soal)` }
    ];

    data.forEach(slice => {
        if (slice.val === 0) return;
        const sliceAngle = (slice.val / total) * (Math.PI * 2);
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.arc(cx, cy, r, startAngle, startAngle + sliceAngle);
        ctx.closePath();
        ctx.fillStyle = slice.color;
        ctx.fill();
        startAngle += sliceAngle;
    });

    ctx.beginPath();
    ctx.arc(cx, cy, 28, 0, Math.PI * 2);
    ctx.fillStyle = getComputedStyle(document.body).getPropertyValue('--bg-color');
    ctx.fill();

    let lx = 225, ly = 60;
    data.forEach(slice => {
        ctx.fillStyle = slice.color;
        ctx.fillRect(lx, ly, 14, 14);
        ctx.fillStyle = getComputedStyle(document.body).getPropertyValue('--text-color');
        ctx.font = 'bold 12px sans-serif';
        ctx.fillText(slice.label, lx + 22, ly + 11);
        ly += 28;
    });
}

function resetQuiz() {
    localStorage.removeItem('studyweb_afps_state');
    quizData = [];
    userAnswers = {};
    currentIndex = 0;
    currentScreen = 'upload';
    document.getElementById('excelFile').value = '';
    document.getElementById('fileInfoBox').style.display = 'none';
    document.getElementById('startBtn').setAttribute('disabled', 'true');
    switchScreen('screen-upload');
}

function escapeHtml(text) {
    return String(text).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/'/g, '&#39;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}


function getQuestionStatus(q, answer) {
    if (q.type === 'complex') {
        const user = Array.isArray(answer) ? answer : [];
        const correct = String(q.answer || '').split(',');
        const a = user.map(x => String(x).trim().toLowerCase()).sort();
        const b = correct.map(x => String(x).trim().toLowerCase()).sort();
        return a.length && a.length === b.length &&
            a.every((x, i) => x === b[i]) ? 'Benar' : 'Salah';
    }

    if (q.type === 'essay') {
        const user = String(answer || '').trim().toLowerCase();
        const key = String(q.answer || '').trim().toLowerCase();
        if (!user) return 'Belum dijawab';
        return key && (user === key || user.includes(key))
            ? 'Benar' : 'Menunggu pemeriksaan';
    }

    const user = String(answer || '').trim().toLowerCase();
    const key = String(q.answer || '').trim().toLowerCase();
    if (!user) return 'Belum dijawab';
    return key && user === key ? 'Benar' : 'Salah';
}

function getQuestionStatus(q, answer) {
    if (q.type === 'complex') {
        const user = Array.isArray(answer) ? answer : [];
        const correct = String(q.answer || '').split(',');
        const a = user.map(x => String(x).trim().toLowerCase()).sort();
        const b = correct.map(x => String(x).trim().toLowerCase()).sort();
        return a.length && a.length === b.length &&
            a.every((x, i) => x === b[i]) ? 'Benar' : 'Salah';
    }

    if (q.type === 'essay') {
        const user = String(answer || '').trim().toLowerCase();
        const key = String(q.answer || '').trim().toLowerCase();
        if (!user) return 'Belum dijawab';
        return key && (user === key || user.includes(key))
            ? 'Benar' : 'Menunggu pemeriksaan';
    }

    const user = String(answer || '').trim().toLowerCase();
    const key = String(q.answer || '').trim().toLowerCase();
    if (!user) return 'Belum dijawab';
    return key && user === key ? 'Benar' : 'Salah';
}


// Ekspor hasil kuis ke Excel.
function exportQuizResult() {
    try {
        if (typeof XLSX === 'undefined' || !XLSX.utils) {
            alert('Fitur Excel belum tersedia. Periksa koneksi internet lalu muat ulang halaman.');
            return;
        }

        if (typeof quizData === 'undefined' ||
            !Array.isArray(quizData) || quizData.length === 0) {
            alert('Belum ada data kuis yang bisa diunduh.');
            return;
        }

        const answers = typeof userAnswers !== 'undefined'
            ? userAnswers : [];

        const rows = quizData.map((q, i) => {
            const answer = answers[i] ?? '';
            return {
                Nomor: i + 1,
                Pertanyaan: q.text || '',
                Tipe: q.type || '',
                'Jawaban Kamu': Array.isArray(answer)
                    ? answer.join(', ') : String(answer),
                'Kunci Jawaban': q.answer || '',
                Status: getQuestionStatus(q, answer)
            };
        });

        const correct = rows.filter(r => r.Status === 'Benar').length;
        const pending = rows.filter(
            r => r.Status === 'Menunggu pemeriksaan'
        ).length;
        const wrong = rows.length - correct - pending;
        const scored = rows.length - pending;
        const score = scored ? Math.round(correct / scored * 100) : 0;

        const summary = [
            ['HASIL KUIS STUDYWEB AFPS', ''],
            ['Tanggal', new Date().toLocaleString('id-ID')],
            ['Jumlah soal', rows.length],
            ['Benar', correct],
            ['Salah / kosong', wrong],
            ['Menunggu pemeriksaan', pending],
            ['Nilai akhir', score],
            ['Status', 'Hasil kuis']
        ];

        const questions = quizData.map(q => {
            const options = Array.isArray(q.options) ? q.options : [];
            return {
                Question: q.text || '',
                'Question Type': q.type === 'mc' ? 'MC' :
                    q.type === 'complex' ? 'Complex' :
                    q.type === 'essay' ? 'Essay' : 'Table',
                'Option 1': options[0] || '',
                'Option 2': options[1] || '',
                'Option 3': options[2] || '',
                'Option 4': options[3] || '',
                'Option 5': options[4] || '',
                'Correct Answer': q.answer || ''
            };
        });

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(
            wb, XLSX.utils.aoa_to_sheet(summary), 'Ringkasan'
        );
        XLSX.utils.book_append_sheet(
            wb, XLSX.utils.json_to_sheet(rows), 'Jawaban'
        );
        XLSX.utils.book_append_sheet(
            wb, XLSX.utils.json_to_sheet(questions), 'Data Soal'
        );

        const stamp = new Date().toISOString().replace(/[:.]/g, '-');
        const filename = 'Hasil-Kuis-' + stamp + '.xlsx';

        XLSX.writeFile(wb, filename, { compression: true });

    } catch (error) {
        console.error('Gagal mengunduh hasil kuis:', error);
        alert(
            'Unduhan Excel gagal: ' +
            (error && error.message ? error.message : 'Kesalahan tidak diketahui.')
        );
    }
}



function showStudyNotice(message) {
    let notice = document.getElementById("study-custom-notice");

    if (!notice) {
        notice = document.createElement("div");
        notice.id = "study-custom-notice";
        notice.className = "study-custom-notice";
        notice.setAttribute("role", "status");
        notice.setAttribute("aria-live", "polite");
        notice.innerHTML = `
            <div class="study-notice-icon">✓</div>
            <div class="study-notice-content">
                <strong>Berhasil!</strong>
                <span class="study-notice-message"></span>
            </div>
            <button type="button" class="study-notice-close" aria-label="Tutup">×</button>
        `;
        document.body.appendChild(notice);

        notice.querySelector(".study-notice-close").addEventListener("click", () => {
            notice.classList.remove("show");
        });
    }

    notice.querySelector(".study-notice-message").textContent = message;
    notice.classList.remove("show");
    void notice.offsetWidth;
    notice.classList.add("show");

    clearTimeout(window.studyNoticeTimer);
    window.studyNoticeTimer = setTimeout(() => {
        notice.classList.remove("show");
    }, 3500);
}

