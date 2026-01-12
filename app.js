let taipeiData = null;
let banqiaoData = null;
let allResults = [];
let filteredResults = [];
let minConsecutiveHours = 3; // 預設為3小時

document.getElementById('taipeiFile').addEventListener('change', function(e) {
    handleFileSelect(e, 'taipei');
});

document.getElementById('banqiaoFile').addEventListener('change', function(e) {
    handleFileSelect(e, 'banqiao');
});

document.getElementById('analyzeBtn').addEventListener('click', analyzeData);
document.getElementById('coachFilter').addEventListener('change', applyFilters);
document.getElementById('storeFilter').addEventListener('change', applyFilters);
document.getElementById('dateFilter').addEventListener('change', applyFilters);
document.getElementById('hoursFilter').addEventListener('change', function() {
    minConsecutiveHours = parseInt(this.value);
    analyzeData(); // 重新分析資料
});
document.getElementById('clearFiltersBtn').addEventListener('click', clearFilters);
document.getElementById('exportBtn').addEventListener('click', exportResults);
document.getElementById('closeModal').addEventListener('click', closeExportModal);
document.getElementById('closeModalBtn').addEventListener('click', closeExportModal);
document.getElementById('copyAgainBtn').addEventListener('click', copyToClipboard);

function handleFileSelect(event, store) {
    const file = event.target.files[0];
    if (!file) return;
    
    const reader = new FileReader();
    const fileNameSpan = store === 'taipei' ? 'taipeiFileName' : 'banqiaoFileName';
    document.getElementById(fileNameSpan).textContent = file.name;
    
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        
        if (store === 'taipei') {
            taipeiData = parseExcelData(workbook, '台北旗艦店');
        } else {
            banqiaoData = parseExcelData(workbook, '板橋店');
        }
        
        checkIfReady();
    };
    
    reader.readAsArrayBuffer(file);
}

function parseExcelData(workbook, storeName) {
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });
    
    const coachSchedules = {};
    
    // 從第2行開始（跳過標題行）
    for (let i = 1; i < jsonData.length; i++) {
        const row = jsonData[i];
        if (!row || row.length < 3) continue;
        
        const date = row[0];
        const coachInfo = row[1];
        const availableTimes = row[2];
        
        if (!date || !coachInfo || !availableTimes) continue;
        
        const dateStr = formatDate(date);
        
        // 從教練資訊中提取教練名稱（格式：場館 - 教練名）
        const coachName = coachInfo.split(' - ')[1] || coachInfo;
        
        // 解析可預約時段（格式："12:00, 14:00, 15:00"）
        const times = availableTimes.toString().split(',').map(t => {
            const trimmed = t.trim();
            // 移除冒號，統一格式為 HHMM
            return trimmed.replace(':', '');
        }).filter(t => t.length === 4);
        
        if (!coachSchedules[coachName]) {
            coachSchedules[coachName] = {};
        }
        
        if (!coachSchedules[coachName][dateStr]) {
            coachSchedules[coachName][dateStr] = [];
        }
        
        coachSchedules[coachName][dateStr].push(...times);
    }
    
    // 排序時間
    for (let coach in coachSchedules) {
        for (let date in coachSchedules[coach]) {
            coachSchedules[coach][date].sort();
        }
    }
    
    return {
        store: storeName,
        schedules: coachSchedules
    };
}

function formatDate(excelDate) {
    if (typeof excelDate === 'string') {
        return excelDate;
    }
    
    const date = new Date((excelDate - 25569) * 86400 * 1000);
    const year = date.getFullYear();
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const day = String(date.getDate()).padStart(2, '0');
    return `${year}-${month}-${day}`;
}


function checkIfReady() {
    const analyzeBtn = document.getElementById('analyzeBtn');
    if (taipeiData && banqiaoData) {
        analyzeBtn.disabled = false;
    }
}

function analyzeData() {
    document.getElementById('loading').style.display = 'block';
    document.getElementById('results').style.display = 'none';
    
    setTimeout(() => {
        allResults = [];
        
        if (taipeiData) {
            const taipeiResults = findConsecutiveSlots(taipeiData);
            allResults.push(...taipeiResults);
        }
        
        if (banqiaoData) {
            const banqiaoResults = findConsecutiveSlots(banqiaoData);
            allResults.push(...banqiaoResults);
        }
        
        filteredResults = [...allResults];
        populateCoachFilter();
        displayResults(filteredResults);
        document.getElementById('loading').style.display = 'none';
    }, 100);
}

function findConsecutiveSlots(data) {
    const results = [];
    const { store, schedules } = data;
    
    for (let coachName in schedules) {
        for (let date in schedules[coachName]) {
            const times = schedules[coachName][date];
            
            if (times.length < minConsecutiveHours) continue;
            
            const consecutiveGroups = findConsecutiveGroups(times);
            
            for (let group of consecutiveGroups) {
                if (group.length >= minConsecutiveHours) {
                    results.push({
                        coach: coachName,
                        store: store,
                        date: date,
                        startTime: group[0],
                        endTime: addHourToTime(group[group.length - 1]),
                        hours: group.length,
                        slots: group
                    });
                }
            }
        }
    }
    
    return results;
}

function findConsecutiveGroups(times) {
    const groups = [];
    let currentGroup = [];
    
    const sortedTimes = times.sort();
    
    for (let i = 0; i < sortedTimes.length; i++) {
        if (currentGroup.length === 0) {
            currentGroup.push(sortedTimes[i]);
        } else {
            const lastTime = currentGroup[currentGroup.length - 1];
            const currentTime = sortedTimes[i];
            
            if (isConsecutiveHour(lastTime, currentTime)) {
                currentGroup.push(currentTime);
            } else {
                if (currentGroup.length >= minConsecutiveHours) {
                    groups.push([...currentGroup]);
                }
                currentGroup = [currentTime];
            }
        }
    }
    
    if (currentGroup.length >= minConsecutiveHours) {
        groups.push(currentGroup);
    }
    
    return groups;
}

function isConsecutiveHour(time1, time2) {
    const hour1 = parseInt(time1.substring(0, 2));
    const hour2 = parseInt(time2.substring(0, 2));
    
    return hour2 - hour1 === 1;
}

function addHourToTime(time) {
    const hour = parseInt(time.substring(0, 2));
    const minute = time.substring(2);
    const newHour = hour + 1;
    return `${String(newHour).padStart(2, '0')}${minute}`;
}

function displayResults(results) {
    const resultsSection = document.getElementById('results');
    const resultsBody = document.getElementById('resultsBody');
    const resultsCount = document.getElementById('resultsCount');
    const noResults = document.getElementById('noResults');
    const resultsTable = document.getElementById('resultsTable');
    
    resultsSection.style.display = 'block';
    resultsBody.innerHTML = '';
    
    if (results.length === 0) {
        resultsTable.style.display = 'none';
        noResults.style.display = 'block';
        resultsCount.textContent = '';
    } else {
        resultsTable.style.display = 'table';
        noResults.style.display = 'none';
        resultsCount.textContent = `找到 ${results.length} 個連續空堂時段`;
        
        results.sort((a, b) => {
            if (a.date !== b.date) return a.date.localeCompare(b.date);
            if (a.store !== b.store) return a.store.localeCompare(b.store);
            if (a.coach !== b.coach) return a.coach.localeCompare(b.coach);
            return a.startTime.localeCompare(b.startTime);
        });
        
        results.forEach(result => {
            const row = document.createElement('tr');
            
            const timeRange = `${formatTimeDisplay(result.startTime)}-${formatTimeDisplay(result.endTime)}`;
            
            row.innerHTML = `
                <td>${result.coach}</td>
                <td>${result.store}</td>
                <td>${result.date}</td>
                <td>${timeRange}</td>
                <td>${result.hours} 小時</td>
            `;
            
            resultsBody.appendChild(row);
        });
    }
}

function formatTimeDisplay(time) {
    const hour = time.substring(0, 2);
    const minute = time.substring(2);
    return `${hour}:${minute}`;
}

function populateCoachFilter() {
    const coachFilter = document.getElementById('coachFilter');
    const coaches = [...new Set(allResults.map(r => r.coach))].sort();
    
    coachFilter.innerHTML = '<option value="">全部教練</option>';
    coaches.forEach(coach => {
        const option = document.createElement('option');
        option.value = coach;
        option.textContent = coach;
        coachFilter.appendChild(option);
    });
}

function applyFilters() {
    const coachFilter = document.getElementById('coachFilter').value;
    const storeFilter = document.getElementById('storeFilter').value;
    const dateFilter = document.getElementById('dateFilter').value;
    
    filteredResults = allResults.filter(result => {
        if (coachFilter && result.coach !== coachFilter) return false;
        if (storeFilter && result.store !== storeFilter) return false;
        if (dateFilter && result.date !== dateFilter) return false;
        return true;
    });
    
    displayResults(filteredResults);
}

function clearFilters() {
    document.getElementById('coachFilter').value = '';
    document.getElementById('storeFilter').value = '';
    document.getElementById('dateFilter').value = '';
    document.getElementById('hoursFilter').value = '3'; // 重設為預設值3小時
    
    minConsecutiveHours = 3;
    analyzeData(); // 重新分析資料
}

function exportResults() {
    if (filteredResults.length === 0) {
        alert('沒有資料可以匯出');
        return;
    }
    
    // 取得場館名稱（如果有篩選特定場館）
    const storeFilter = document.getElementById('storeFilter').value;
    const storeName = storeFilter || '所有場館';
    
    // 取得月份範圍
    const dates = filteredResults.map(r => r.date);
    const months = [...new Set(dates.map(d => d.substring(0, 7)))].sort();
    const monthRange = getMonthRange(months);
    
    // 組織資料：按日期分組，只取可作為連續時段起始點的時段
    const groupedData = {};
    filteredResults.forEach(result => {
        const dateKey = result.date.substring(5); // 移除年份，只保留月-日
        if (!groupedData[dateKey]) {
            groupedData[dateKey] = new Set();
        }
        
        // 計算有多少個可能的起始點
        // 例如：4小時連續(13,14,15,16)，選3小時時
        // 可能的起始點：13（13,14,15）和14（14,15,16）
        // 所以只輸出13,14
        const possibleStartPoints = Math.max(1, result.slots.length - minConsecutiveHours + 1);
        const slotsToAdd = result.slots.slice(0, possibleStartPoints);
        slotsToAdd.forEach(slot => {
            groupedData[dateKey].add(slot);
        });
    });
    
    // 排序日期
    const sortedDates = Object.keys(groupedData).sort();
    
    // 建立輸出文字
    let outputText = `以下為目前${monthRange}「${storeName}」的一對一剩餘預約時段，陸續還是會有學生預約，若有確定的時段再跟我們說唷！謝謝！\n\n`;
    
    sortedDates.forEach(date => {
        const times = Array.from(groupedData[date]).sort();
        const formattedDate = date.replace('-', '/');
        const formattedTimes = times.join(' ');
        outputText += `${formattedDate} ${formattedTimes}\n`;
    });
    
    // 顯示模態框並複製到剪貼簿
    document.getElementById('exportText').value = outputText;
    document.getElementById('exportModal').style.display = 'flex';
    
    // 複製到剪貼簿
    copyToClipboard();
}

function getMonthRange(months) {
    if (months.length === 0) return '';
    if (months.length === 1) {
        return months[0].substring(5).replace('-', '月') + '月份';
    }
    const firstMonth = months[0].substring(5).replace('-', '');
    const lastMonth = months[months.length - 1].substring(5).replace('-', '');
    return `${firstMonth}-${lastMonth}月份`;
}

function copyToClipboard() {
    const textarea = document.getElementById('exportText');
    textarea.select();
    textarea.setSelectionRange(0, 99999); // 支援行動裝置
    
    try {
        document.execCommand('copy');
        showToast();
    } catch (err) {
        // 如果瀏覽器不支援 execCommand，使用 Clipboard API
        if (navigator.clipboard) {
            navigator.clipboard.writeText(textarea.value).then(() => {
                showToast();
            }).catch(() => {
                alert('複製失敗，請手動選取文字複製');
            });
        } else {
            alert('複製失敗，請手動選取文字複製');
        }
    }
}

function showToast() {
    const toast = document.getElementById('copyToast');
    toast.classList.add('show');
    setTimeout(() => {
        toast.classList.remove('show');
    }, 2000);
}

function closeExportModal() {
    document.getElementById('exportModal').style.display = 'none';
}