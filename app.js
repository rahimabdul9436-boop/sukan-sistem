// Data awal
let records = JSON.parse(localStorage.getItem('sukanRecords')) || [];

// Elemen DOM
const entryForm = document.getElementById('entryForm');
const recordsBody = document.getElementById('recordsBody');

// Nilai mata untuk setiap pingat
const medalPoints = {
    'Emas': 6,
    'Perak': 5,
    'Gangsa': 4,
    'Aluminium': 3,
    'Kuprum': 2,
    'Zink': 1
};

// Inisialisasi
document.addEventListener('DOMContentLoaded', function() {
    loadRecords();
    updateDisplay();
    updateCharts();
    
    // Setup form submission
    entryForm.addEventListener('submit', function(e) {
        e.preventDefault();
        
        const newRecord = {
            id: Date.now(),
            name: document.getElementById('athleteName').value,
            event: document.getElementById('event').value,
            gender: document.getElementById('gender').value,
            house: document.getElementById('house').value,
            medal: document.getElementById('medal').value,
            date: new Date().toLocaleString('ms-MY')
        };
        
        records.push(newRecord);
        saveRecords();
        updateDisplay();
        updateCharts();
        
        // Reset form
        entryForm.reset();
        
        alert('Rekod berjaya ditambah! 🎉');
    });
});

// Fungsi simpan ke localStorage
function saveRecords() {
    localStorage.setItem('sukanRecords', JSON.stringify(records));
}

// Fungsi muat rekod
function loadRecords() {
    const saved = localStorage.getItem('sukanRecords');
    if (saved) {
        records = JSON.parse(saved);
    }
}

// Fungsi kemaskini paparan
function updateDisplay() {
    // Update jadual rekod
    recordsBody.innerHTML = '';
    records.forEach(record => {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${record.name}</td>
            <td>${record.event}</td>
            <td>${record.gender}</td>
            <td>${record.house}</td>
            <td><span class="medal-icon ${getMedalClass(record.medal)}"></span> ${record.medal}</td>
            <td class="action-buttons">
                <button class="btn btn-danger" onclick="deleteRecord(${record.id})">Padam</button>
                <button class="btn" onclick="editRecord(${record.id})">Edit</button>
            </td>
        `;
        recordsBody.appendChild(row);
    });
    
    // Update pungutan rumah sukan
    updateHouseMedals();
    
    // Update olahragawan/olahragawati
    updateTopAthletes();
}

// Fungsi kemaskini pungutan rumah sukan
function updateHouseMedals() {
    const houses = ['Merah', 'Kuning', 'Hijau'];
    
    houses.forEach(house => {
        const houseRecords = records.filter(r => r.house === house);
        const medalCount = countMedals(houseRecords);
        const totalPoints = calculatePoints(houseRecords);
        
        const medalText = `
            🥇 Emas: ${medalCount.Emas || 0}<br>
            🥈 Perak: ${medalCount.Perak || 0}<br>
            🥉 Gangsa: ${medalCount.Gangsa || 0}<br>
            🏅 Aluminium: ${medalCount.Aluminium || 0}<br>
            🎖️ Kuprum: ${medalCount.Kuprum || 0}<br>
            ⭐ Zink: ${medalCount.Zink || 0}<br>
            <strong>Jumlah Mata: ${totalPoints}</strong>
        `;
        
        document.getElementById(`${house.toLowerCase()}Medals`).innerHTML = medalText;
    });
}

// Fungsi kemaskini olahragawan/olahragawati
function updateTopAthletes() {
    const maleAthletes = {};
    const femaleAthletes = {};
    
    // Kumpulkan pingat setiap atlet
    records.forEach(record => {
        const athleteList = record.gender === 'Lelaki' ? maleAthletes : femaleAthletes;
        
        if (!athleteList[record.name]) {
            athleteList[record.name] = {
                name: record.name,
                house: record.house,
                medals: { Emas: 0, Perak: 0, Gangsa: 0, Aluminium: 0, Kuprum: 0, Zink: 0 },
                points: 0
            };
        }
        
        athleteList[record.name].medals[record.medal]++;
        athleteList[record.name].points += medalPoints[record.medal];
    });
    
    // Cari atlet terbaik
    const topMale = Object.values(maleAthletes)
        .sort((a, b) => b.points - a.points)[0];
    
    const topFemale = Object.values(femaleAthletes)
        .sort((a, b) => b.points - a.points)[0];
    
    // Update display
    if (topMale) {
        document.getElementById('olahragawanName').textContent = topMale.name;
        document.getElementById('olahragawanMedals').innerHTML = `
            ${countTotalMedals(topMale.medals)} pingat<br>
            <small>${topMale.points} mata • Rumah ${topMale.house}</small>
        `;
    }
    
    if (topFemale) {
        document.getElementById('olahragawatiName').textContent = topFemale.name;
        document.getElementById('olahragawatiMedals').innerHTML = `
            ${countTotalMedals(topFemale.medals)} pingat<br>
            <small>${topFemale.points} mata • Rumah ${topFemale.house}</small>
        `;
    }
}

// Fungsi padam rekod
function deleteRecord(id) {
    if (confirm('Adakah anda pasti ingin memadam rekod ini?')) {
        records = records.filter(record => record.id !== id);
        saveRecords();
        updateDisplay();
        updateCharts();
    }
}

// Fungsi edit rekod
function editRecord(id) {
    const record = records.find(r => r.id === id);
    if (!record) return;
    
    document.getElementById('athleteName').value = record.name;
    document.getElementById('event').value = record.event;
    document.getElementById('gender').value = record.gender;
    document.getElementById('house').value = record.house;
    document.getElementById('medal').value = record.medal;
    
    // Padam rekod lama
    records = records.filter(r => r.id !== id);
    updateDisplay();
}

// Fungsi export ke Excel
function exportToExcel() {
    if (records.length === 0) {
        alert('Tiada data untuk diexport!');
        return;
    }
    
    const wsData = [
        ['Nama Atlet', 'Acara', 'Jantina', 'Rumah Sukan', 'Pingat', 'Tarikh'],
        ...records.map(r => [r.name, r.event, r.gender, r.house, r.medal, r.date])
    ];
    
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    XLSX.utils.book_append_sheet(wb, ws, 'Pungutan Pingat');
    XLSX.writeFile(wb, 'Pungutan_Pingat_Rumah_Sukan.xlsx');
    
    alert('Data berjaya diexport ke Excel! 📊');
}

// Fungsi kemaskini carta
function updateCharts() {
    const ctx1 = document.getElementById('houseChart').getContext('2d');
    const ctx2 = document.getElementById('medalChart').getContext('2d');
    
    // Data untuk carta rumah sukan
    const houses = ['Merah', 'Kuning', 'Hijau'];
    const housePoints = houses.map(house => {
        const houseRecords = records.filter(r => r.house === house);
        return calculatePoints(houseRecords);
    });
    
    // Data untuk carta pengagihan pingat
    const medalTypes = ['Emas', 'Perak', 'Gangsa', 'Aluminium', 'Kuprum', 'Zink'];
    const medalCounts = medalTypes.map(type => 
        records.filter(r => r.medal === type).length
    );
    
    // Hancurkan carta lama jika ada
    if (window.houseChart) window.houseChart.destroy();
    if (window.medalChart) window.medalChart.destroy();
    
    // Carta 1: Mata Rumah Sukan
    window.houseChart = new Chart(ctx1, {
        type: 'bar',
        data: {
            labels: houses,
            datasets: [{
                label: 'Jumlah Mata',
                data: housePoints,
                backgroundColor: ['#FF6B6B', '#FFD93D', '#6BCB77'],
                borderColor: ['#FF4757', '#FF9F1A', '#4D96FF'],
                borderWidth: 2
            }]
        },
        options: {
            responsive: true,
            plugins: {
                legend: { display: false },
                title: {
                    display: true,
                    text: 'Kedudukan Mata Rumah Sukan',
                    color: '#8A2BE2',
                    font: { size: 16 }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    grid: { color: 'rgba(138, 43, 226, 0.1)' }
                }
            }
        }
    });
    
    // Carta 2: Pengagihan Pingat
    window.medalChart = new Chart(ctx2, {
        type: 'doughnut',
        data: {
            labels: medalTypes,
            datasets: [{
                data: medalCounts,
                backgroundColor: [
                    '#FFD700', '#C0C0C0', '#CD7F32',
                    '#A9A9A9', '#B87333', '#7D7D7D'
                ],
                borderWidth: 2,
                borderColor: 'white'
            }]
        },
        options: {
            responsive: true,
            plugins: {
                legend: { position: 'bottom' },
                title: {
                    display: true,
                    text: 'Pengagihan Jenis Pingat',
                    color: '#8A2BE2',
                    font: { size: 16 }
                }
            }
        }
    });
}

// Fungsi pembantu
function countMedals(records) {
    const counts = { Emas: 0, Perak: 0, Gangsa: 0, Aluminium: 0, Kuprum: 0, Zink: 0 };
    records.forEach(record => {
        counts[record.medal]++;
    });
    return counts;
}

function calculatePoints(records) {
    return records.reduce((total, record) => {
        return total + (medalPoints[record.medal] || 0);
    }, 0);
}

function countTotalMedals(medalObj) {
    return Object.values(medalObj).reduce((a, b) => a + b, 0);
}

function getMedalClass(medal) {
    const classes = {
        'Emas': 'gold',
        'Perak': 'silver',
        'Gangsa': 'bronze',
        'Aluminium': 'aluminium',
        'Kuprum': 'copper',
        'Zink': 'zinc'
    };
    return classes[medal] || '';
}

// Fungsi untuk reset semua data (untuk testing)
function resetAllData() {
    if (confirm('PERINGATAN: Ini akan memadam semua data. Teruskan?')) {
        localStorage.removeItem('sukanRecords');
        records = [];
        updateDisplay();
        updateCharts();
        alert('Semua data telah dipadam.');
    }
}