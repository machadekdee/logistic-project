// 1. --- Global Variables & Initialization ---
let carsData = {};
let tasksData = {};
let requestsData = [];
let adminsData = []; 
let calendarDate = new Date();
let currentEditId = null;
let selectedDateStr = "";

// Ensure Firebase is initialized
function initFirebase() {
    const firebaseConfig = {
      apiKey: "AIzaSyD6GfTwM-kzMSvj8FeEm2skXhA0CGTPQTk",
      authDomain: "logistictni.firebaseapp.com",
      databaseURL: "https://logistictni-default-rtdb.asia-southeast1.firebasedatabase.app",
      projectId: "logistictni",
      storageBucket: "logistictni.firebasestorage.app",
      messagingSenderId: "118164385680",
      appId: "1:118164385680:web:227ad6de39459b791d0d15",
      measurementId: "G-LPJ76LTHC4"
    };

    if (typeof firebase !== 'undefined') {
        if (!firebase.apps.length) {
            firebase.initializeApp(firebaseConfig);
        }
        window.database = firebase.database();
        
        // References
        window.carsRef = window.database.ref('cars');
        window.tasksRef = window.database.ref('tasks');
        window.requestsRef = window.database.ref('requests');
        window.adminsRef = window.database.ref('admins');
        
        setupFirebaseListeners();
    } else {
        console.error("Firebase SDK not loaded correctly.");
    }
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initFirebase);
} else {
    initFirebase();
}

// 2. --- Firebase Listeners ---
function setupFirebaseListeners() {
    if(!window.carsRef) return;
    
    window.carsRef.on('value', (snapshot) => {
        carsData = snapshot.val() || {};
        renderDashboard();
        updateCarSelectOptions();
    });
    
    window.tasksRef.on('value', (snapshot) => {
        tasksData = snapshot.val() || {};
        renderCalendar();
    });
    
    window.requestsRef.on('value', (snapshot) => {
        requestsData = snapshot.val() ? Object.values(snapshot.val()) : [];
        renderRequests();
    });
    
    window.adminsRef.on('value', (snapshot) => {
        const data = snapshot.val();
        adminsData = [];
        if (data) {
            Object.keys(data).forEach(key => {
                adminsData.push({ id: key, ...data[key] });
            });
        }
        renderAdmins();
    });
}

// 3. --- EXPORT FUNCTIONS ---
window.showExportOptions = function() {
    if(typeof Swal === 'undefined') { alert("กำลังโหลด Library กรุณารอสักครู่..."); return; }
    
    Swal.fire({
        title: 'Export Report',
        html: '<p class="text-sm text-gray-400">เลือกรูปแบบรายงานที่ต้องการ</p>',
        icon: 'info',
        showDenyButton: true,
        showCancelButton: true,
        confirmButtonText: '<i class="fa-solid fa-file-excel"></i> Excel (ข้อมูลดิบครบถ้วน)',
        denyButtonText: '<i class="fa-solid fa-file-pdf"></i> PDF (กราฟสรุป + ตาราง)',
        cancelButtonText: 'ยกเลิก',
        confirmButtonColor: '#1d6f42', 
        denyButtonColor: '#d40000',
        background: '#18181b',
        color: '#fff'
    }).then((result) => {
        if (result.isConfirmed) {
            handleExport('xlsx');
        } else if (result.isDenied) {
            handleExport('pdf');
        }
    });
}

window.handleExport = async function(type) {
    const now = new Date().toISOString().split('T')[0];
    
    if (type === 'xlsx') {
        if(typeof XLSX === 'undefined') { Swal.fire({icon:'error', title:'Error', text:'Library XLSX ไม่โหลด'}); return; }
        
        const wb = XLSX.utils.book_new();

        // Sheet 1: Dashboard Overview & Cars
        let ready=0, busy=0, maint=0;
        const carsArr = Object.values(carsData).map(c => {
            if(c.status === 'Ready') ready++;
            else if(c.status === 'InUse') busy++;
            else maint++;
            
            return {
                'รหัสรถ': c.id,
                'ชื่อรุ่น': c.name,
                'สถานะ': c.status,
                'แบตเตอรี่': c.battery + '%',
                'โซนจอดล่าสุด': c.currentZone || 'ไม่ระบุ',
                'รูปแจ้งซ่อม': c.maintenancePhoto ? 'มีรูปภาพ' : '-',
                'เติมน้ำกลั่นล่าสุด': new Date(c.waterRefillDate).toLocaleDateString('th-TH'),
                'ผู้ใช้งานปัจจุบัน': c.assignee || '-',
                'ประเภทงาน': c.jobType || '-'
            };
        });

        const summaryData = [
            {'สรุปภาพรวม': 'จำนวนรถทั้งหมด', 'ค่า': carsArr.length},
            {'สรุปภาพรวม': 'พร้อมใช้งาน', 'ค่า': ready},
            {'สรุปภาพรวม': 'กำลังใช้งาน', 'ค่า': busy},
            {'สรุปภาพรวม': 'แจ้งซ่อม', 'ค่า': maint},
            {}, 
            ...carsArr
        ];
        
        const wsCars = XLSX.utils.json_to_sheet(summaryData);
        XLSX.utils.book_append_sheet(wb, wsCars, "Dashboard_Cars");

        // Sheet 2: Checklist Logs
        const tasksArr = [];
        Object.keys(tasksData).sort().forEach(dateKey => {
            const t = tasksData[dateKey];
            const dateObj = new Date(dateKey);
            const dateTh = dateObj.toLocaleDateString('th-TH', {day:'numeric', month:'short', year:'2-digit'});
            tasksArr.push({
                'วันที่ (System)': dateKey,
                'วันที่ (ไทย)': dateTh,
                'รายวัน (เช็คระบบ)': t.daily ? `✅ ${t.daily}` : '❌',
                'รายสัปดาห์ (ชาร์จแบต)': t.weekly ? `✅ ${t.weekly}` : '-',
                'รายเดือน (เติมน้ำ)': t.monthly ? `✅ ${t.monthly}` : '-'
            });
        });
        const wsTasks = XLSX.utils.json_to_sheet(tasksArr);
        XLSX.utils.book_append_sheet(wb, wsTasks, "Checklist_Log");

        // Sheet 3: Requests History
        const sortedReqs = [...requestsData].sort((a,b) => new Date(b.date) - new Date(a.date));
        const reqArr = sortedReqs.map(r => ({
            'วันที่/เวลา': new Date(r.date).toLocaleDateString('th-TH') + ' ' + new Date(r.date).toLocaleTimeString('th-TH', {hour:'2-digit', minute:'2-digit'}),
            'ประเภท': r.type,
            'ผู้ขอเบิก': r.name,
            'รหัสรถ': r.car,
            'ชื่อรถ': carsData[r.car] ? carsData[r.car].name : '-'
        }));
        const wsReq = XLSX.utils.json_to_sheet(reqArr);
        XLSX.utils.book_append_sheet(wb, wsReq, "Requests_Log");

        XLSX.writeFile(wb, `Forklift_Full_Report_${now}.xlsx`);
        
    } else if (type === 'pdf') {
        if(!window.jspdf || !window.Chart) { Swal.fire({icon:'error', title:'Error', text:'Library PDF/Chart ไม่โหลด'}); return; }
        
        let ready=0, busy=0, maint=0;
        Object.values(carsData).forEach(c => {
            if(c.status === 'Ready') ready++;
            else if(c.status === 'InUse') busy++;
            else maint++;
        });

        // Chart Generation
        const canvas = document.getElementById('pdfChartCanvas');
        if(!canvas) { alert("Canvas Error"); return; }
        const ctx = canvas.getContext('2d');
        
        if(window.pdfChartInstance) window.pdfChartInstance.destroy();

        window.pdfChartInstance = new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels: ['Ready', 'In Use', 'Maintenance'],
                datasets: [{
                    data: [ready, busy, maint],
                    backgroundColor: ['#22c55e', '#3b82f6', '#ef4444'],
                    borderWidth: 0
                }]
            },
            options: {
                responsive: false,
                animation: false, 
                plugins: { 
                    legend: { position: 'right' },
                    title: { display: true, text: 'Car Status Overview' }
                }
            }
        });

        await new Promise(r => setTimeout(r, 500));
        const chartImg = canvas.toDataURL('image/png');

        // Create PDF
        const { jsPDF } = window.jspdf;
        const doc = new jsPDF();

        doc.setFontSize(20);
        doc.text("Forklift Management Report", 14, 20);
        doc.setFontSize(10);
        doc.text("Date: " + new Date().toLocaleDateString('th-TH'), 14, 28);

        doc.text("1. Dashboard Overview:", 14, 40);
        doc.addImage(chartImg, 'PNG', 15, 45, 120, 60);

        doc.text("2. Car Zones & Status:", 14, 110);
        const carRows = Object.values(carsData).map(c => [
            c.id, 
            c.name, 
            c.status, 
            c.currentZone || '-'
        ]);
        doc.autoTable({
            head: [["ID", "Name", "Status", "Current Zone"]],
            body: carRows,
            startY: 115,
        });

        let finalY = doc.lastAutoTable.finalY || 150;

        doc.text("3. Recent Requests History:", 14, finalY + 15);
        const reqRows = [...requestsData]
            .sort((a,b) => new Date(b.date) - new Date(a.date))
            .slice(0, 15)
            .map(r => [
                new Date(r.date).toLocaleDateString('th-TH'),
                r.type,
                r.name,
                carsData[r.car] ? carsData[r.car].name : r.car
            ]);

        doc.autoTable({
            head: [["Date", "Type", "Requester", "Car"]],
            body: reqRows,
            startY: finalY + 20,
        });

        doc.save(`Forklift_Summary_${now}.pdf`);
    }
}

// 4. --- Login System ---
window.handleLogin = function(e) {
    e.preventDefault();
    const u = document.getElementById('username').value.trim();
    const p = document.getElementById('password').value.trim();
    
    if(u === 'admin' && p === 'tnidtld01') {
        proceedLogin();
        return;
    }

    if(window.adminsRef) {
        window.adminsRef.orderByChild('username').equalTo(u).once('value', snapshot => {
            let found = false;
            snapshot.forEach(child => {
                const userData = child.val();
                if(userData.password === p) found = true;
            });

            if(found) proceedLogin();
            else Swal.fire({icon:'error', title:'เข้าสู่ระบบไม่สำเร็จ', text:'Username หรือ Password ไม่ถูกต้อง', background:'#18181b', color:'#fff'});
        });
    } else {
        Swal.fire({icon:'error', title:'Database Disconnected', background:'#18181b', color:'#fff'});
    }
}

function proceedLogin() {
    document.getElementById('login-screen').classList.add('hidden');
    document.getElementById('app-container').classList.remove('hidden');
    startClock();
    renderAll();
    setTimeout(showSmartLoginAlert, 500); 
}

// 5. --- Render Functions ---
function renderAll() {
    renderDashboard();
    renderRequests();
    renderAdmins();
    updateCarSelectOptions();
}

function renderDashboard() {
    const grid = document.getElementById('dashboard-car-grid');
    if(!grid) return;
    grid.innerHTML = '';
    let ready=0, busy=0, maint=0;

    if(Object.keys(carsData).length === 0) {
        grid.innerHTML = '<div class="col-span-full text-center text-gray-500 py-10">ยังไม่มีรถในระบบ กรุณากด "เพิ่มรถใหม่"</div>';
    }

    for(const [key, car] of Object.entries(carsData)) {
        const today = new Date();
        const refillDate = new Date(car.waterRefillDate || new Date());
        const waterDiff = Math.abs(today - refillDate);
        const waterDaysUsed = Math.floor(waterDiff / (1000 * 60 * 60 * 24)); 
        const daysLeft = Math.max(0, 30 - waterDaysUsed);
        const waterPct = Math.min(100, Math.max(0, (daysLeft/30)*100));

        let badge="", border="", actionBtn="";
        
        if(car.status === 'Ready') { 
            badge = "bg-green-500/20 text-green-500"; border = "border-green-500/30"; ready++; 
        }
        else if (car.status === 'InUse') { 
            badge = "bg-blue-500/20 text-blue-500"; border = "border-blue-500/30"; busy++; 
            actionBtn = `
            <div class="bg-dark-900 p-3 rounded-lg border border-gray-700 mt-4 mb-2">
                <div class="text-xs text-gray-400 mb-1">ผู้ขับขี่ปัจจุบัน:</div>
                <div class="text-white font-bold flex justify-between items-center">
                    <span>${car.assignee || 'ไม่ระบุ'}</span>
                    <span class="text-[10px] bg-gray-700 px-2 py-0.5 rounded text-gray-300 border border-gray-600">${car.jobType || '-'}</span>
                </div>
            </div>
            <button onclick="endJob('${key}')" class="w-full bg-red-600/80 hover:bg-red-600 text-white text-xs font-bold py-2 rounded transition"><i class="fa-solid fa-flag-checkered mr-1"></i> กดจบงาน (คืนรถ)</button>`;
        } 
        else { 
            badge = "bg-red-500/20 text-red-500"; border = "border-red-500/30"; maint++; 
        }

        // --- แก้ไข: ลบ absolute, เพิ่ม style flex items-center ---
        let zoneBadge = car.currentZone ? `<span class="bg-gray-700 text-gray-300 text-[10px] px-2 py-1 rounded border border-gray-600 flex items-center gap-1"><i class="fa-solid fa-location-dot text-accent-500"></i> ${car.currentZone}</span>` : '';
        let photoBtn = car.maintenancePhoto ? `<button onclick="viewImage('${car.maintenancePhoto}')" class="text-xs bg-red-900/50 text-red-400 px-2 py-1 rounded mt-2 border border-red-900 hover:bg-red-900 transition w-full"><i class="fa-solid fa-image"></i> ดูรูปแจ้งซ่อม</button>` : '';

        grid.innerHTML += `
        <div class="bg-dark-800 p-6 rounded-xl border ${border} relative group shadow-lg flex flex-col justify-between">
            <div>
                <div class="flex justify-between items-start mb-2">
                    <div><h4 class="font-bold text-white text-lg">${car.name}</h4><div class="text-xs text-gray-500 font-mono">${car.id}</div></div>
                    <button onclick="openEdit('${key}')" class="text-gray-500 hover:text-white bg-dark-900 p-2 rounded-lg transition"><i class="fa-solid fa-gear"></i></button>
                </div>
                
                <div class="flex items-center gap-2 mb-4">
                    <span class="${badge} px-3 py-1 rounded-full text-[10px] font-bold uppercase">${car.status === 'InUse' ? 'กำลังใช้งาน' : car.status}</span>
                    ${zoneBadge}
                </div>
                ${actionBtn}
                ${car.status === 'Maintenance' ? photoBtn : ''}
                ${car.status !== 'InUse' ? `
                <div class="mt-2 space-y-4">
                    <div>
                        <div class="flex justify-between text-xs text-gray-400 mb-1"><span>แบตเตอรี่</span><span class="text-white font-bold">${car.battery}%</span></div>
                        <div class="w-full bg-dark-900 h-2 rounded-full"><div class="bg-accent-500 h-2 rounded-full" style="width:${car.battery}%"></div></div>
                    </div>
                    <div>
                        <div class="flex justify-between text-xs text-gray-400 mb-1"><span>น้ำกลั่น (${daysLeft} วัน)</span><span class="text-white font-bold">${Math.round(waterPct)}%</span></div>
                        <div class="w-full bg-dark-900 h-2 rounded-full"><div class="bg-blue-500 h-2 rounded-full" style="width:${waterPct}%"></div></div>
                    </div>
                </div>` : ''}
            </div>
        </div>`;
    }

    if(document.getElementById('dash-ready')) document.getElementById('dash-ready').innerText = ready;
    if(document.getElementById('dash-busy')) document.getElementById('dash-busy').innerText = busy;
    if(document.getElementById('dash-maintenance')) document.getElementById('dash-maintenance').innerText = maint;
    calculateMonthlyScore();
}

function calculateMonthlyScore() {
    const today = new Date();
    const day = today.getDate();
    const year = today.getFullYear(), month = today.getMonth();
    const daysInMonth = new Date(year, month+1, 0).getDate();
    
    let dailyTotal = daysInMonth, dailyDone = 0;
    for(let d=1; d<=daysInMonth; d++) {
        const dateStr = `${year}-${String(month+1).padStart(2,'0')}-${String(d).padStart(2,'0')}`;
        const t = tasksData[dateStr] || {};
        if(t.daily) dailyDone++;
    }
    
    let weeklyTotal = 0, weeklyDone = 0;
    for(let d=1; d<=daysInMonth; d++) {
        const currentDayDate = new Date(year, month, d);
        if(currentDayDate.getDay() === 1) { 
            const dateStr = `${year}-${String(month+1).padStart(2,'0')}-${String(d).padStart(2,'0')}`;
            const t = tasksData[dateStr] || {};
            weeklyTotal++;
            if(t.weekly) weeklyDone++;
        }
    }
    
    let monthlyTotal = 1, monthlyDone = 0;
    const dateStr1 = `${year}-${String(month+1).padStart(2,'0')}-01`;
    const t1 = tasksData[dateStr1] || {};
    if(t1.monthly) monthlyDone = 1;
    
    updateProgress('daily', dailyDone, dailyTotal);
    updateProgress('weekly', weeklyDone, weeklyTotal);
    updateProgress('monthly', monthlyDone, monthlyTotal);

    let totalTasks = dailyTotal + weeklyTotal + monthlyTotal;
    let totalDone = dailyDone + weeklyDone + monthlyDone;
    let pct = totalTasks > 0 ? Math.round((totalDone/totalTasks)*100) : 0;
    
    const scoreEl = document.getElementById('dash-monthly-score');
    if(scoreEl) {
        scoreEl.innerText = pct + '%';
        scoreEl.className = `text-4xl font-bold ${pct >= 80 ? 'text-status-green' : pct >= 50 ? 'text-status-yellow' : 'text-status-red'}`;
    }
}

function updateProgress(id, done, total) {
    const bar = document.getElementById(`prog-${id}-bar`);
    const txt = document.getElementById(`prog-${id}-txt`);
    
    if(total === 0) {
        if(bar) bar.style.width = '0%';
        if(txt) { txt.innerText = "รอตรวจสอบ"; txt.className = "text-gray-500"; }
    } else {
        const pct = Math.round((done / total) * 100);
        if(bar) bar.style.width = pct + '%';
        if(txt) { 
            txt.innerText = done + '/' + total; 
            txt.className = pct === 100 ? "text-status-green" : (pct >= 50 ? "text-status-yellow" : "text-status-red");
        }
    }
}

function renderAdmins() {
    const grid = document.getElementById('admin-grid');
    if(!grid) return;
    grid.innerHTML = '';
    
    grid.innerHTML += `
    <div class="bg-dark-800 p-6 rounded-xl border border-gray-800 flex flex-col items-center text-center relative group animate-fade-in">
        <div class="w-20 h-20 rounded-full bg-gray-700 mb-4 overflow-hidden border-2 border-accent-500"><img src="https://cdn-icons-png.flaticon.com/512/3135/3135715.png" class="w-full h-full object-cover"></div>
        <h4 class="font-bold text-white">Admin Main</h4>
        <p class="text-xs text-accent-500 font-bold uppercase mb-2">System Manager</p>
        <span class="bg-green-500/10 text-green-500 text-[10px] px-2 py-0.5 rounded font-bold">Online</span>
    </div>`;

    adminsData.forEach((d) => {
        grid.innerHTML += `<div class="bg-dark-800 p-6 rounded-xl border border-gray-800 flex flex-col items-center text-center relative group animate-fade-in">
            <button onclick="deleteAdmin('${d.id}')" class="absolute top-2 right-2 text-gray-500 hover:text-red-500 bg-dark-900 p-1.5 rounded transition text-xs z-10"><i class="fa-solid fa-trash"></i></button>
            <div class="w-20 h-20 rounded-full bg-gray-700 mb-4 overflow-hidden border-2 border-accent-500"><img src="${d.img || 'https://cdn-icons-png.flaticon.com/512/3135/3135715.png'}" class="w-full h-full object-cover"></div>
            <h4 class="font-bold text-white">${d.name}</h4>
            <p class="text-xs text-accent-500 font-bold uppercase mb-2">${d.pos}</p>
            <span class="bg-green-500/10 text-green-500 text-[10px] px-2 py-0.5 rounded font-bold">Online</span>
        </div>`;
    });
}

function renderRequests() {
    const list = document.getElementById('recent-request-list');
    if(!list) return;
    list.innerHTML = requestsData.length ? '' : '<div class="text-center text-gray-600 text-xs">ว่างเปล่า</div>';
    const sortedRequests = [...requestsData].sort((a,b) => new Date(b.date) - new Date(a.date));
    
    sortedRequests.forEach(r => {
        const d = new Date(r.date).toLocaleDateString('th-TH');
        list.innerHTML += `<div class="bg-dark-900 p-3 rounded border border-gray-700 mb-2"><div class="flex justify-between text-white text-xs font-bold"><span>${r.type}</span><span>${d}</span></div><div class="text-xs text-gray-500">${r.name} - ${r.car}</div></div>`;
    });
}

// 6. --- Alerts & Notifications ---
function showSmartLoginAlert() {
    const today = new Date();
    const day = today.getDate();
    const year = today.getFullYear(), month = today.getMonth();
    
    let missedHtml = "";
    let missedCount = 0;
    
    for(let d=1; d<day; d++) {
        const dateStr = `${year}-${String(month+1).padStart(2,'0')}-${String(d).padStart(2,'0')}`;
        const t = tasksData[dateStr] || {};
        const checkDate = new Date(year, month, d);

        let missedItems = [];
        if(!t.daily) missedItems.push("รายวัน");
        if(checkDate.getDay() === 1 && !t.weekly) missedItems.push("รายสัปดาห์");
        if(d===1 && !t.monthly) missedItems.push("รายเดือน");
        
        if(missedItems.length > 0) {
            missedCount++;
            missedHtml += `<li class="text-red-400">วันที่ ${d}: ขาด ${missedItems.join(', ')}</li>`;
        }
    }

    let todayHtml = `<li class="text-gray-300"><i class="fa-solid fa-check text-accent-500 mr-2"></i> งานรายวัน: เช็คระบบเบื้องต้น</li>`;
    if(today.getDay() === 1) todayHtml += `<li class="text-gray-300"><i class="fa-solid fa-bolt text-yellow-500 mr-2"></i> งานรายสัปดาห์: ชาร์จแบตเตอรี่</li>`;
    if(day===1) todayHtml += `<li class="text-gray-300"><i class="fa-solid fa-droplet text-green-500 mr-2"></i> งานรายเดือน: เติมน้ำกลั่น</li>`;

    let finalHtml = "";
    if(missedCount > 0) {
        finalHtml += `<div class="mb-4 text-left border-b border-gray-700 pb-2"><strong class="text-red-500 text-lg"><i class="fa-solid fa-triangle-exclamation"></i> งานค้างที่ลืมเช็ค!</strong><ul class="mt-2 text-sm space-y-1">${missedHtml}</ul></div>`;
    }
    finalHtml += `<div class="text-left"><strong class="text-white text-lg"><i class="fa-solid fa-calendar-day"></i> สิ่งที่ต้องทำวันนี้</strong><ul class="mt-2 text-sm space-y-1">${todayHtml}</ul></div>`;

    Swal.fire({
        title: 'สรุปสถานะการทำงาน',
        html: finalHtml,
        background: '#18181b',
        confirmButtonColor: '#f97316',
        confirmButtonText: 'รับทราบ'
    });
}

// 7. --- Modals & Actions ---
window.updateCarSelectOptions = function() {
    const select = document.getElementById('req-car');
    if(!select) return;
    select.innerHTML = '';
    for(const [key, car] of Object.entries(carsData)) {
        select.innerHTML += `<option value="${key}">${car.id} - ${car.name} (${car.status})</option>`;
    }
}

window.openAddCarModal = function() { document.getElementById('add-car-modal').classList.remove('hidden'); document.getElementById('add-car-modal').classList.add('flex'); }

window.handleAddCar = function(e) {
    e.preventDefault();
    if(!window.carsRef) return;

    const id = document.getElementById('new-car-id').value.trim();
    const name = document.getElementById('new-car-name').value.trim();
    
    if(!id || !name) {
        Swal.fire({icon:'error', title:'กรุณากรอกข้อมูลให้ครบ', background:'#18181b', color:'#fff'});
        return;
    }
    
    if(carsData[id]) {
        Swal.fire({icon:'error', title:'รหัสรถซ้ำ', background:'#18181b', color:'#fff'});
        return;
    }
    
    const newCar = {
        id: id,
        name: name,
        status: 'Ready',
        battery: 100,
        waterRefillDate: new Date().toISOString(),
        assignee: null,
        jobType: null,
        currentZone: 'Zone A (Manual)'
    };
    
    window.carsRef.child(id).set(newCar)
    .then(() => {
        sendSystemLog("เพิ่มรถใหม่", `รหัส: ${id}\nรุ่น: ${name}`);
        closeModal('add-car-modal');
        e.target.reset();
        Swal.fire({icon:'success', title:'เพิ่มรถสำเร็จ', timer:1500, showConfirmButton:false, background:'#18181b', color:'#fff'});
    })
    .catch((error) => Swal.fire({icon:'error', title:'Error', text: error.message, background:'#18181b', color:'#fff'}));
}

window.deleteCar = function() {
    if(!currentEditId) return;
    Swal.fire({title:'ยืนยันลบ?', text:'ข้อมูลจะหายไปถาวร', icon:'warning', showCancelButton:true, confirmButtonColor:'#d33', background:'#18181b', color:'#fff'})
    .then((result) => {
        if(result.isConfirmed) {
            window.carsRef.child(currentEditId).remove();
            sendSystemLog("ลบข้อมูลรถ", `รหัสรถที่ถูกลบ: ${currentEditId}`);
            closeModal('edit-modal');
            Swal.fire({icon:'success', title:'ลบเรียบร้อย', timer:1500, showConfirmButton:false, background:'#18181b', color:'#fff'});
        }
    });
}

window.handleRequest = function(e) {
    e.preventDefault();
    const type = document.getElementById('req-type').value.trim();
    const name = document.getElementById('req-name').value.trim();
    const carId = document.getElementById('req-car').value;
    const car = carsData[carId];

    if(!name || !car) { Swal.fire({icon:'error', title:'ข้อมูลไม่ครบ', background:'#18181b', color:'#fff'}); return; }
    if(car.status !== 'Ready') { Swal.fire({icon:'error', title:'รถไม่ว่าง', background:'#18181b', color:'#fff'}); return; }

    const newRequest = { type, name, car: carId, date: new Date().toISOString() };
    window.requestsRef.push(newRequest);
    
    window.carsRef.child(carId).update({
        status: 'InUse',
        assignee: name,
        jobType: type
    });
    
    sendSystemLog("มีการขอใช้รถ", `ผู้ขอ: ${name}\nรถ: ${carId} (${car.name})\nประเภท: ${type}`);
    e.target.reset();
    Swal.fire({icon:'success', title:'บันทึกสำเร็จ', background:'#18181b', color:'#fff'});
}

// ✅ 2. END JOB - FIX TEXT VISIBILITY & ZONES
window.endJob = async function(carId) {
    const { value: zone } = await Swal.fire({
        title: '📍 ยืนยันจบงาน',
        text: 'กรุณาระบุโซนที่นำรถไปจอดคืน',
        icon: 'question',
        input: 'select',
        inputOptions: {
            'Zone A (Manual)': 'Zone A (Manual)',
            'Zone B (Power Truck)': 'Zone B (Power Truck)',
            'Zone C (Reach Truck)': 'Zone C (Reach Truck)'
        },
        inputPlaceholder: 'เลือกโซนจอด...',
        showCancelButton: true,
        confirmButtonColor: '#22c55e',
        cancelButtonColor: '#d33',
        confirmButtonText: 'คืนรถ',
        background: '#18181b',
        color: '#ffffffff',
        customClass: {
            input: '!text-gray-900 bg-white' // --- แก้ไข: บังคับสีดำ !text-gray-900 ---
        },
        inputValidator: (value) => {
            if (!value) {
                return 'กรุณาเลือกโซนที่จอดคืน!'
            }
        }
    });

    if (zone) {
        window.carsRef.child(carId).update({ 
            status: 'Ready', 
            assignee: null, 
            jobType: null,
            currentZone: zone 
        });
        sendSystemLog("จบงาน/คืนรถ", `รถคันที่: ${carId}\nสถานะ: พร้อมใช้งาน\n📍 จอดคืนที่: ${zone}`);
        Swal.fire({icon:'success', title:'คืนรถเรียบร้อย', text:`จอดไว้ที่ ${zone}`, background:'#18181b', color:'#fff', timer:1500, showConfirmButton:false});
    }
}

// 8. --- Checklist Functions ---
window.renderCalendar = function() {
    const year = calendarDate.getFullYear(), month = calendarDate.getMonth();
    const thaiMonths = ["ม.ค.","ก.พ.","มี.ค.","เม.ย.","พ.ค.","มิ.ย.","ก.ค.","ส.ค.","ก.ย.","ต.ค.","พ.ย.","ธ.ค."];
    const header = document.getElementById('calendar-header');
    if(header) header.innerText = `${thaiMonths[month]} ${year+543}`;
    
    const firstDay = new Date(year, month, 1).getDay();
    const daysInMonth = new Date(year, month+1, 0).getDate();
    const grid = document.getElementById('calendar-grid');
    if(!grid) return;
    grid.innerHTML = '';
    const today = new Date();
    const isCurrentMonth = today.getMonth() === month && today.getFullYear() === year;

    for(let i=0; i<firstDay; i++) grid.innerHTML+=`<div class="bg-dark-900 h-28 border-r border-b border-gray-800"></div>`;
    
    for(let d=1; d<=daysInMonth; d++) {
        const dateStr = `${year}-${String(month+1).padStart(2,'0')}-${String(d).padStart(2,'0')}`;
        const t = tasksData[dateStr] || {};
        
        let dots = '<div class="flex gap-1 justify-center mt-2 h-2">';
        if(t.daily) dots+=`<div class="w-1.5 h-1.5 rounded-full bg-accent-500"></div>`;
        if(t.weekly) dots+=`<div class="w-1.5 h-1.5 rounded-full bg-status-yellow"></div>`;
        if(t.monthly) dots+=`<div class="w-1.5 h-1.5 rounded-full bg-status-green"></div>`;
        dots+='</div>';

        let extraClass = (isCurrentMonth && d === today.getDate()) ? "today-highlight text-white" : "text-gray-500 group-hover:text-white";

        grid.innerHTML += `<div onclick="openChecklist('${dateStr}', ${d})" class="bg-dark-800 h-28 border-r border-b border-gray-800 hover:bg-dark-700 cursor-pointer p-2 flex flex-col items-center justify-between group transition relative ${extraClass}">
            <span class="text-sm font-bold">${d}</span>
            <div class="flex flex-col items-center gap-1">${dots}</div>
        </div>`;
    }
}

window.openChecklist = function(dateStr, dayNum) {
    selectedDateStr = dateStr;
    document.getElementById('modal-title').innerText = dateStr;
    document.getElementById('checklist-modal').classList.remove('hidden');
    document.getElementById('checklist-modal').classList.add('flex');
    const t = tasksData[dateStr] || {};
    
    const [y, m, d] = dateStr.split('-').map(Number);
    const checkDate = new Date(y, m-1, d);
    const isMonday = checkDate.getDay() === 1;

    enableTaskRow('daily', true, t.daily); 
    enableTaskRow('weekly', isMonday, t.weekly); 
    enableTaskRow('monthly', dayNum === 1, t.monthly);
}

function enableTaskRow(type, allowed, isChecked) {
    const row = document.getElementById(`row-${type}`);
    const checkbox = document.getElementById(`check-${type}`);
    const status = document.getElementById(`status-${type}`);
    
    if(!row || !checkbox || !status) return;

    checkbox.checked = !!isChecked;
    if(isChecked) status.classList.remove('hidden'); else status.classList.add('hidden');
    if(allowed) row.classList.remove('opacity-50', 'pointer-events-none'); else row.classList.add('opacity-50', 'pointer-events-none');
}

window.toggleTask = function(type) {
    const cb = document.getElementById(`check-${type}`);
    const name = document.getElementById('recorder-name').value;
    
    if(!name) { 
        cb.checked = !cb.checked; 
        Swal.fire({
            toast:true, 
            position:'top', 
            icon:'warning', 
            title:'กรุณากรอกชื่อผู้บันทึกก่อน', 
            background:'#333', 
            color:'#fff', 
            showConfirmButton:false, 
            timer:1500
        }); 
        return; 
    }
    
    if(cb.checked) {
        window.tasksRef.child(selectedDateStr).update({ [type]: name });
        let taskName = "";
        if(type === 'daily') taskName = "งานรายวัน (เช็คระบบ)";
        else if(type === 'weekly') taskName = "งานรายสัปดาห์ (ชาร์จแบต)";
        else if(type === 'monthly') taskName = "งานรายเดือน (เติมน้ำกลั่น)";
        sendSystemLog("บันทึก Checklist งานซ่อมบำรุง", `วันที่: ${selectedDateStr}\nรายการ: ${taskName}\nผู้บันทึก: ${name}`);
    } else {
        window.tasksRef.child(selectedDateStr).child(type).remove();
    }
}

// 9. --- Admin & Edit Functions ---
window.openEdit = function(key) {
    currentEditId = key;
    const car = carsData[key];
    document.getElementById('edit-car-name').innerText = car.name;
    document.getElementById('edit-battery').value = car.battery;
    document.getElementById('edit-status').value = car.status === 'InUse' ? 'Ready' : car.status;
    const diff = Math.abs(new Date() - new Date(car.waterRefillDate || new Date()));
    document.getElementById('edit-water-days').innerText = (30 - Math.ceil(diff/(1000*60*60*24))) + " วัน";
    
    document.getElementById('maint-pic').value = "";
    toggleMaintenanceInput();

    document.getElementById('edit-modal').classList.remove('hidden');
    document.getElementById('edit-modal').classList.add('flex');
}

window.toggleMaintenanceInput = function() {
    const status = document.getElementById('edit-status').value;
    const div = document.getElementById('maintenance-upload-div');
    if(status === 'Maintenance') div.classList.remove('hidden');
    else div.classList.add('hidden');
}

window.viewImage = function(imgSrc) {
    Swal.fire({
        imageUrl: imgSrc,
        imageAlt: 'Maintenance Photo',
        background: '#18181b',
        showCloseButton: true,
        showConfirmButton: false
    });
}

window.refillWater = function() {
    if(!currentEditId) return;
    const now = new Date();
    window.carsRef.child(currentEditId).update({ waterRefillDate: now.toISOString() });
    sendSystemLog("บำรุงรักษา", `รถ: ${currentEditId}\nรายการ: เติมน้ำกลั่น/รีเซ็ตรอบ`);
    document.getElementById('edit-water-days').innerText = "30 วัน";
    Swal.fire({toast:true, icon:'success', title:'รีเซ็ตค่าแล้ว', background:'#333', color:'#fff', timer:1000, showConfirmButton:false});
}

window.saveEdit = function() {
    const batteryVal = parseInt(document.getElementById('edit-battery').value, 10);
    const statusVal = document.getElementById('edit-status').value;
    const fileInput = document.getElementById('maint-pic');

    if(isNaN(batteryVal) || batteryVal < 0 || batteryVal > 100) return;
    
    const updates = { status: statusVal, battery: batteryVal };

    const finalizeSave = () => {
        window.carsRef.child(currentEditId).update(updates);
        
        let details = `รถ: ${currentEditId}\nสถานะใหม่: ${statusVal}\nแบตเตอรี่: ${batteryVal}%`;
        if(statusVal === 'Maintenance' && updates.maintenancePhoto) {
            details += `\n📸 มีการแนบรูปภาพความเสียหาย`;
        } else if (statusVal !== 'Maintenance') {
            window.carsRef.child(currentEditId).child('maintenancePhoto').remove();
        }

        sendSystemLog("แก้ไขสถานะรถ", details);
        closeModal('edit-modal');
        Swal.fire({icon:'success', title:'บันทึกแล้ว', timer:1500, showConfirmButton:false, background:'#18181b', color:'#fff'});
    };

    if (statusVal === 'Maintenance' && fileInput.files && fileInput.files[0]) {
        const reader = new FileReader();
        reader.onload = (evt) => {
            updates.maintenancePhoto = evt.target.result; 
            finalizeSave();
        };
        reader.readAsDataURL(fileInput.files[0]);
    } else {
        finalizeSave();
    }
}

window.openAddAdminModal = function() { document.getElementById('admin-modal').classList.remove('hidden'); document.getElementById('admin-modal').classList.add('flex'); }

window.addAdmin = function(e) { 
    e.preventDefault(); 
    if(!window.adminsRef) return;
    
    const name = document.getElementById('admin-name').value.trim();
    const pos = document.getElementById('admin-pos').value.trim();
    const user = document.getElementById('admin-user').value.trim();
    const pass = document.getElementById('admin-pass').value.trim();
    const fileInput = document.getElementById('admin-pic');
    
    if(!name || !pos || !user || !pass) {
        Swal.fire({icon:'error', title:'กรุณากรอกข้อมูลให้ครบ', background:'#18181b', color:'#fff'});
        return;
    }

    const saveToFirebase = (imgUrl) => {
        window.adminsRef.push({
            name: name,
            pos: pos,
            username: user,
            password: pass,
            img: imgUrl
        }).then(() => {
            sendSystemLog("เพิ่มผู้ดูแลระบบ", `ชื่อ: ${name}\nตำแหน่ง: ${pos}\nUsername: ${user}`);
            closeModal('admin-modal');
            Swal.fire({icon:'success', title:'สำเร็จ', timer:1500, showConfirmButton:false, background:'#18181b', color:'#fff'});
            e.target.reset();
        });
    };

    if (fileInput && fileInput.files && fileInput.files[0]) {
        const reader = new FileReader();
        reader.onload = (evt) => saveToFirebase(evt.target.result);
        reader.readAsDataURL(fileInput.files[0]);
    } else {
        saveToFirebase('https://cdn-icons-png.flaticon.com/512/3135/3135715.png');
    }
}

window.deleteAdmin = function(adminKey) {
    Swal.fire({title:'ยืนยันลบ?', icon:'warning', showCancelButton:true, confirmButtonColor:'#d33', background:'#18181b', color:'#fff'})
    .then((result) => {
        if(result.isConfirmed) {
            window.adminsRef.child(adminKey).remove();
            Swal.fire({icon:'success', title:'ลบเรียบร้อย', timer:1000, showConfirmButton:false, background:'#18181b', color:'#fff'});
        }
    });
}

// 10. --- Helper & Navigation ---
window.changeMonth = function(d) { calendarDate.setMonth(calendarDate.getMonth()+d); renderCalendar(); }
window.closeModal = function(id) { document.getElementById(id).classList.add('hidden'); document.getElementById(id).classList.remove('flex'); }
window.toggleSidebar = function() { document.body.classList.toggle('mobile-open'); }
window.showPage = function(id) {
    ['dashboard','checklist','form','admin','teachers'].forEach(p => document.getElementById('page-'+p).classList.add('hidden'));
    document.getElementById('page-'+id).classList.remove('hidden');
    document.querySelectorAll('.sidebar-link').forEach(l => l.classList.remove('active'));
    if(document.getElementById('nav-'+id)) document.getElementById('nav-'+id).classList.add('active');
    if(id==='checklist') renderCalendar();
    if(id==='teachers') loadTeachers();
    document.body.classList.remove('mobile-open');
}

// Static Teachers Data
const teachersData = [
    { name: 'อาจารย์วุฒิพงษ์ ปะวะสาร', eng: 'Wuttipong Pawasarn', pos: 'รองคณบดี ฝ่ายวิชาการ วิจัย และบริการวิชาการ', img: 'https://www.tni.ac.th/dt/img/about/tea1.jpg' },
    { name: 'อาจารย์กฤษณะ สุรียะ', eng: 'Kritsana Sureeya', pos: 'ผู้ช่วยคณบดี ฝ่ายกิจกรรมนักศึกษา', img: 'https://www.tni.ac.th/dt/img/about/tea3.jpg' },
    { name: 'อาจารย์ชีวาพร ไชยพันธ์', eng: 'Chewaphorn Chaiyaphan', pos: 'ประธานหลักสูตร', img: 'https://www.tni.ac.th/dt/img/about/tea5.jpg' },
    { name: 'อาจารย์วสันต์ กัลยา', eng: 'Wasan Kallaya', pos: 'ผู้ช่วยประธานหลักสูตร', img: 'https://www.tni.ac.th/dt/img/about/tea4.jpg' },
    { name: 'อาจารย์สุรเดช ภัทรวิเชียร', eng: 'Suradech Phattrawichean', pos: 'อาจารย์ผู้รับผิดชอบหลักสูตร', img: 'https://www.tni.ac.th/dt/img/about/tea12.jpg' },
];

window.loadTeachers = function() {
    const grid = document.getElementById('teachers-grid');
    if(!grid) return;
    grid.innerHTML = '';
    teachersData.forEach((teacher) => {
        grid.innerHTML += `
            <div class="bg-dark-800 rounded-xl border border-gray-800 overflow-hidden hover:border-accent-500/50 transition shadow-lg group">
                <div class="relative h-80 bg-dark-900 overflow-hidden flex items-center justify-center">
                    <img src="${teacher.img}" alt="${teacher.name}" class="w-full h-full object-cover object-top">
                </div>
                <div class="p-5">
                    <h4 class="font-bold text-white text-sm line-clamp-2">${teacher.name}</h4>
                    <p class="text-xs text-gray-400 mb-3 line-clamp-1">${teacher.eng}</p>
                    <p class="text-[11px] text-gray-500 border-t border-gray-700 pt-3 line-clamp-3">${teacher.pos}</p>
                </div>
            </div>`;
    });
}

function startClock() {
    setInterval(() => {
        const now = new Date();
        const timeEl = document.getElementById('clock-time');
        const dateEl = document.getElementById('clock-date');
        if(timeEl) timeEl.innerText = now.toLocaleTimeString('th-TH',{hour:'2-digit',minute:'2-digit'});
        if(dateEl) dateEl.innerText = now.toLocaleDateString('th-TH',{weekday:'short', day:'numeric', month:'short'});
    }, 1000);
}

// 11. --- LINE OA LOG SYSTEM ---
async function sendSystemLog(action, details) {
    const gasUrl = "https://script.google.com/macros/s/AKfycbzcczzWSbt82PFjAOerSREviQpiOEuzo6mxw9ZXJPn1EUtu-3PhJg3wtls0DUVgWTUGXA/exec"; 
    
    const time = new Date().toLocaleString('th-TH');
    const msg = `📝 SYSTEM LOG: ${action}\n------------------\n${details}\n------------------\n⏰ ${time}`;

    try {
        await fetch(gasUrl, {
            method: "POST",
            mode: "no-cors",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ message: msg })
        });
        console.log("Log sent to LINE OA");
    } catch (error) {
        console.error("Log Error:", error);
    }
}