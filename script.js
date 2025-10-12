// 막대그래프/도넛그래프 하이라이트 인덱스 변수 (그래프 함수보다 위에 선언)
let barHighlightIdx = null;
let donutHighlightIdx = null;

// 막대그래프 데이터
const barLabels = ['도서상이', '부재간섭', '정보누락', '시공성 검토', '표기오류'];
const barData = [5, 3, 2, 4, 1];
// 원형그래프 데이터
const donutData = [6, 3, 2, 4, 1, 2];
const donutLabels = ['데이터센터', '공동주택', '물류창고', '상업시설', '문화시설', '기타'];
const chartColors = ['#4a90e2', '#50e3c2', '#f5a623', '#b8e986', '#9013fe', '#d0021b'];

// 막대그래프 그리기
function drawBarChart(canvasId, data, labels) {
    const canvas = document.getElementById(canvasId);
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const w = canvas.width, h = canvas.height;
    ctx.clearRect(0, 0, w, h);
    const barWidth = 40;
    const gap = (w - data.length * barWidth) / (data.length + 1);
    const maxVal = Math.max(...data);
    const total = data.reduce((acc, v) => acc + v, 0);
    data.forEach((val, i) => {
        const barHeight = (val / maxVal) * (h - 40);
        const x = gap + i * (barWidth + gap);
        const y = h - barHeight - 30;
        ctx.save();
        if (barHighlightIdx === i) ctx.shadowColor = '#4a90e2';
        if (barHighlightIdx === i) ctx.shadowBlur = 16;
        ctx.fillStyle = chartColors[i % chartColors.length];
        ctx.fillRect(x, y, barWidth, barHeight);
        ctx.restore();
        ctx.fillStyle = '#444';
        ctx.font = '12px Arial';
        ctx.textAlign = 'center';
        ctx.fillText(labels[i], x + barWidth / 2, h - 10);
        // 숫자와 비율 표시
        const percent = total > 0 ? Math.round((val / total) * 100) : 0;
        ctx.fillText(`${val} (${percent}%)`, x + barWidth / 2, y - 5);
    });
}
// 도넛차트 그리기
function drawDonutChart(canvasId, data, labels) {
    const canvas = document.getElementById(canvasId);
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const w = canvas.width, h = canvas.height;
    ctx.clearRect(0, 0, w, h);
    const total = data.reduce((acc, v) => acc + v, 0);
    let startAngle = -Math.PI / 2;
    data.forEach((value, i) => {
        const angle = (value / total) * (Math.PI * 2);
        ctx.save();
        if (donutHighlightIdx === i) ctx.shadowColor = '#4a90e2';
        if (donutHighlightIdx === i) ctx.shadowBlur = 16;
        ctx.beginPath();
        ctx.arc(w / 2, h / 2, 80, startAngle, startAngle + angle, false);
        ctx.arc(w / 2, h / 2, 50, startAngle + angle, startAngle, true);
        ctx.closePath();
        ctx.fillStyle = chartColors[i % chartColors.length];
        ctx.fill();
        ctx.restore();
        const midAngle = startAngle + angle / 2;
        const labelX = w / 2 + Math.cos(midAngle) * 90;
        const labelY = h / 2 + Math.sin(midAngle) * 90;
        ctx.fillStyle = '#444';
        ctx.font = '12px Arial';
        ctx.textAlign = 'center';
        ctx.fillText(labels[i], labelX, labelY);
        // 숫자와 비율 표시
        const percent = total > 0 ? Math.round((value / total) * 100) : 0;
        const valueX = w / 2 + Math.cos(midAngle) * 65;
        const valueY = h / 2 + Math.sin(midAngle) * 65;
        ctx.fillStyle = '#222';
        ctx.font = 'bold 13px Arial';
        ctx.fillText(`${value} (${percent}%)`, valueX, valueY);
        startAngle += angle;
    });
}
drawBarChart('barChart', barData, barLabels);
drawDonutChart('donutChart', donutData, donutLabels);

// 엑셀/CSV 파일 파싱 및 데이터 테이블, 검토 상세 데이터 표시
document.getElementById('excelFile').addEventListener('change', function (e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = function (evt) {
        const data = evt.target.result;
        let workbook;
        if (file.name.endsWith('.csv')) {
            workbook = XLSX.read(data, { type: 'binary', codepage: 65001 });
        } else {
            workbook = XLSX.read(data, { type: 'binary' });
        }
        const firstSheet = workbook.SheetNames[0];
        const sheetData = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheet], { header: 1 });
        // 데이터 테이블 표시
        renderDataTable(sheetData);
        // 검토 상세 데이터 테이블 채우기
        renderReviewDetailTable(sheetData);
        // 자동으로 데이터 테이블 섹션 활성화
        document.querySelectorAll('.sidebar-item').forEach(i => i.classList.remove('active'));
        const dtItem = document.querySelector('.sidebar-item[data-section="datatable"]');
        if (dtItem) dtItem.classList.add('active');
        document.getElementById('dashboardSection').style.display = 'none';
        document.getElementById('datatableSection').style.display = '';
        // 예시: 첫 번째 행은 라벨, 두 번째 행부터 데이터로 가정
        if (sheetData.length > 1) {
            const labels = sheetData[0].slice(1);
            const barData = sheetData.slice(1).map(row => row[1]);
            drawBarChart('barChart', barData, labels);
            // 도넛차트용 데이터도 필요시 가공
        }
    };
    reader.readAsBinaryString(file);
});

// 데이터 테이블 렌더링 함수
function renderDataTable(sheetData) {
    const thead = document.querySelector('#dataTable thead');
    const tbody = document.querySelector('#dataTable tbody');
    thead.innerHTML = '';
    tbody.innerHTML = '';
    if (!sheetData || sheetData.length === 0) return;
    // 헤더
    const headerRow = document.createElement('tr');
    sheetData[0].forEach(cell => {
        const th = document.createElement('th');
        th.textContent = cell;
        headerRow.appendChild(th);
    });
    thead.appendChild(headerRow);
    // 데이터
    for (let i = 1; i < sheetData.length; i++) {
        const row = document.createElement('tr');
        sheetData[i].forEach(cell => {
            const td = document.createElement('td');
            td.textContent = cell;
            row.appendChild(td);
        });
        tbody.appendChild(row);
    }
}

// 검토 상세 데이터 테이블 렌더링 함수
function renderReviewDetailTable(sheetData) {
    const tbody = document.getElementById('reviewDetailTableBody');
    if (!tbody) return;
    tbody.innerHTML = '';
    if (!sheetData || sheetData.length === 0) return;
    // 헤더에서 카테고리 인덱스 찾기
    const header = sheetData[0];
    const idx1 = header.findIndex(h => h.includes('검토공종'));
    const idx2 = header.findIndex(h => h.includes('검토내용'));
    const idx3 = header.findIndex(h => h.includes('BIM작성기준'));
    if (idx1 === -1 && idx2 === -1 && idx3 === -1) return;
    for (let i = 1; i < sheetData.length; i++) {
        const row = sheetData[i];
        const tr = document.createElement('tr');
        [idx1, idx2, idx3].forEach(idx => {
            const td = document.createElement('td');
            td.textContent = idx !== -1 && row[idx] !== undefined ? row[idx] : '';
            tr.appendChild(td);
        });
        tbody.appendChild(tr);
    }
}

// 사이드바 메뉴 클릭 이벤트
document.querySelectorAll('.sidebar-item').forEach(item => {
    item.addEventListener('click', function() {
        document.querySelectorAll('.sidebar-item').forEach(i => i.classList.remove('active'));
        this.classList.add('active');
        const section = this.getAttribute('data-section');
        document.getElementById('dashboardSection').style.display = (section === 'dashboard') ? '' : 'none';
        document.getElementById('datatableSection').style.display = (section === 'datatable') ? '' : 'none';
    });
});

// 토글 버튼: 데이터 테이블 보기/대시보드 보기
const toggleBtn = document.getElementById('toggleTableBtn');
if (toggleBtn) {
    toggleBtn.addEventListener('click', function () {
        const dashboard = document.getElementById('dashboardSection');
        const datatable = document.getElementById('datatableSection');
        const showingDatatable = datatable.style.display !== 'none';
        if (showingDatatable) {
            datatable.style.display = 'none';
            dashboard.style.display = '';
            document.querySelectorAll('.sidebar-item').forEach(i => i.classList.remove('active'));
            document.querySelector('.sidebar-item[data-section="dashboard"]').classList.add('active');
        } else {
            datatable.style.display = '';
            dashboard.style.display = 'none';
            document.querySelectorAll('.sidebar-item').forEach(i => i.classList.remove('active'));
            document.querySelector('.sidebar-item[data-section="datatable"]').classList.add('active');
        }
    });
}

// --- 그래프 상세 정보 표시 기능 ---
function showGraphDetail(type, idx) {
    const detail = document.getElementById('graphDetailInfo');
    let html = '';
    if (type === 'bar') {
        html = `<b>이슈 카테고리:</b> ${barLabels[idx]}<br><b>이슈 건수:</b> ${barData[idx]}<br><b>비율:</b> ${Math.round((barData[idx]/barData.reduce((a,b)=>a+b,0))*100)}%`;
    } else if (type === 'donut') {
        html = `<b>용도 카테고리:</b> ${donutLabels[idx]}<br><b>이슈 건수:</b> ${donutData[idx]}<br><b>비율:</b> ${Math.round((donutData[idx]/donutData.reduce((a,b)=>a+b,0))*100)}%`;
    } else if (type === 'region') {
        // 예시: 서울/부산/대전
        const regionData = [
            {name:'서울', count:2, projects:['예시빌딩','스마트센터']},
            {name:'부산', count:1, projects:['테스트타워']},
            {name:'대전', count:1, projects:['스마트센터']}
        ];
        const r = regionData[idx];
        html = `<b>지역:</b> ${r.name}<br><b>프로젝트 수:</b> ${r.count}<br><b>프로젝트 목록:</b> <ul style='margin:6px 0 0 18px;'>${r.projects.map(p=>`<li>${p}</li>`).join('')}</ul>`;
    }
    detail.innerHTML = html;
    detail.style.display = 'block';
}

// 막대그래프 클릭 이벤트
const barCanvas = document.getElementById('barChart');
if (barCanvas) {
    barCanvas.addEventListener('click', function(e) {
        const rect = barCanvas.getBoundingClientRect();
        const x = e.clientX - rect.left;
        const w = barCanvas.width, barWidth = 40;
        const gap = (w - barData.length * barWidth) / (barData.length + 1);
        for (let i = 0; i < barData.length; i++) {
            const bx = gap + i * (barWidth + gap);
            if (x >= bx && x <= bx + barWidth) {
                barHighlightIdx = i;
                drawBarChart('barChart', barData, barLabels);
                showGraphDetail('bar', i);
                break;
            }
        }
    });
}

// 도넛그래프 클릭 이벤트
const donutCanvas = document.getElementById('donutChart');
if (donutCanvas) {
    donutCanvas.addEventListener('click', function(e) {
        const rect = donutCanvas.getBoundingClientRect();
        const x = e.clientX - rect.left - donutCanvas.width/2;
        const y = e.clientY - rect.top - donutCanvas.height/2;
        const r = Math.sqrt(x*x + y*y);
        if (r < 50 || r > 80) return; // 도넛 영역만
        let angle = Math.atan2(y, x);
        if (angle < -Math.PI/2) angle += 2*Math.PI;
        let start = -Math.PI/2;
        const total = donutData.reduce((a,b)=>a+b,0);
        for (let i=0; i<donutData.length; i++) {
            const a = (donutData[i]/total)*Math.PI*2;
            if (angle >= start && angle < start+a) {
                donutHighlightIdx = i;
                drawDonutChart('donutChart', donutData, donutLabels);
                showGraphDetail('donut', i);
                break;
            }
            start += a;
        }
    });
}

// 지도 핀 클릭 이벤트 (SVG)
document.addEventListener('DOMContentLoaded', function() {
    const svg = document.querySelector('.korea-map-svg');
    if (svg) {
        const pins = svg.querySelectorAll('circle');
        pins.forEach((pin, idx) => {
            pin.style.cursor = 'pointer';
            pin.addEventListener('click', function() {
                pins.forEach(p=>p.classList.remove('pin-highlight'));
                pin.classList.add('pin-highlight');
                showGraphDetail('region', idx);
            });
        });
    }
});
