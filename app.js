document.addEventListener('DOMContentLoaded', () => {
    const video = document.getElementById('cctvVideo');
    const countMobil = document.getElementById('count-mobil');
    const countMotor = document.getElementById('count-motor');
    const countBus = document.getElementById('count-bus');
    const countTruk = document.getElementById('count-truk');
    const ctx = document.getElementById('trafficChart').getContext('2d');
    
    let dashboardData = [];
    let trafficChart;
    
    // Inisialisasi Chart.js
    Chart.defaults.color = '#94a3b8';
    Chart.defaults.font.family = 'Inter';
    
    const initChart = () => {
        trafficChart = new Chart(ctx, {
            type: 'line',
            data: {
                labels: Array.from({length: 60}, (_, i) => i),
                datasets: [
                    {
                        label: 'Mobil',
                        data: Array(60).fill(0),
                        borderColor: '#22c55e',
                        tension: 0.4,
                        borderWidth: 2,
                        pointRadius: 0
                    },
                    {
                        label: 'Motor',
                        data: Array(60).fill(0),
                        borderColor: '#f97316',
                        tension: 0.4,
                        borderWidth: 2,
                        pointRadius: 0
                    }
                ]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                animation: { duration: 0 }, // Matikan animasi agar sync lancar
                scales: {
                    y: {
                        beginAtZero: true,
                        grid: { color: 'rgba(255, 255, 255, 0.05)' }
                    },
                    x: {
                        grid: { display: false },
                        title: { display: true, text: 'Waktu (Detik)' }
                    }
                },
                plugins: {
                    legend: { position: 'top', align: 'end' }
                }
            }
        });
    };

    // Ambil data JSON hasil pemrosesan AI
    fetch('dashboard_data.json')
        .then(response => response.json())
        .then(data => {
            dashboardData = data;
            console.log("Data AI berhasil dimuat.");
            initChart();
        })
        .catch(err => console.error("Gagal memuat data JSON:", err));

    // Sinkronisasi data saat video diputar
    video.addEventListener('timeupdate', () => {
        if (dashboardData.length === 0) return;
        
        const currentSec = Math.floor(video.currentTime);
        
        // Cari data yang sesuai dengan detik saat ini
        const frameData = dashboardData.find(d => d.time === currentSec);
        
        if (frameData && frameData.counts) {
            // Update Angka di Panel Atas
            countMobil.innerText = frameData.counts['Mobil'] || 0;
            countMotor.innerText = frameData.counts['Motor'] || 0;
            countBus.innerText = frameData.counts['Bus'] || 0;
            countTruk.innerText = frameData.counts['Truk'] || 0;
            
            // Update Grafik (Sejarah Data)
            // Kumpulkan history dari detik 0 sampai detik saat ini
            let historyMobil = [];
            let historyMotor = [];
            
            for (let i = 0; i <= currentSec; i++) {
                let d = dashboardData.find(x => x.time === i);
                if (d) {
                    historyMobil.push(d.counts['Mobil'] || 0);
                    historyMotor.push(d.counts['Motor'] || 0);
                } else {
                    historyMobil.push(0);
                    historyMotor.push(0);
                }
            }
            
            // Pad array history agar panjangnya sesuai dengan label X axis (60 detik)
            const padLen = 60 - historyMobil.length;
            if(padLen > 0) {
                historyMobil = historyMobil.concat(Array(padLen).fill(null));
                historyMotor = historyMotor.concat(Array(padLen).fill(null));
            }
            
            trafficChart.data.datasets[0].data = historyMobil;
            trafficChart.data.datasets[1].data = historyMotor;
            trafficChart.update();
        }
    });
});

// Interaksi antarmuka APACE AI
// Memastikan setiap menu sidebar membuka halaman yang sesuai.
document.addEventListener('DOMContentLoaded', () => {
    const navItems = document.querySelectorAll('.nav-item');
    const pages = document.querySelectorAll('.page');
    const pageTitle = document.getElementById('page-title');

    navItems.forEach((item) => {
        item.addEventListener('click', (event) => {
            event.preventDefault();
            const targetPage = document.getElementById(`page-${item.dataset.page}`);
            if (!targetPage) return;

            navItems.forEach((nav) => nav.classList.remove('active'));
            pages.forEach((page) => page.classList.remove('active'));
            item.classList.add('active');
            targetPage.classList.add('active');

            const iconClass = item.querySelector('i').className;
            const label = item.textContent.trim();
            pageTitle.innerHTML = `<i class="${iconClass}"></i><span>${label}</span>`;
            document.title = `${label} | APACE AI`;
            document.querySelector('.main-content').scrollTo({ top: 0, behavior: 'smooth' });
        });
    });

    const slider = document.querySelector('.slider');
    const sliderValue = document.querySelector('.slider-val');
    if (slider && sliderValue) {
        slider.addEventListener('input', () => { sliderValue.textContent = `${slider.value}%`; });
    }

    const saveButton = document.querySelector('.btn-save');
    if (saveButton) {
        saveButton.addEventListener('click', () => {
            const original = saveButton.innerHTML;
            saveButton.innerHTML = '<i class="fa-solid fa-check"></i> Pengaturan Tersimpan';
            setTimeout(() => { saveButton.innerHTML = original; }, 2200);
        });
    }

    const donut = document.getElementById('donutChart');
    const bar = document.getElementById('barChart');
    if (window.Chart && donut && bar) {
        new Chart(donut, {
            type: 'doughnut',
            data: { labels: ['Motor', 'Mobil', 'Truk', 'Bus'], datasets: [{ data: [564, 43, 1, 1], backgroundColor: ['#e983aa', '#f4a6bf', '#c986a4', '#f8cad9'], borderWidth: 0 }] },
            options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom' } } }
        });
        new Chart(bar, {
            type: 'bar',
            data: { labels: ['Precision', 'Recall', 'mAP50', 'mAP50-95'], datasets: [{ label: 'Skor Model', data: [0.89, 0.84, 0.88, 0.67], backgroundColor: '#e983aa', borderRadius: 7 }] },
            options: { responsive: true, maintainAspectRatio: false, scales: { y: { beginAtZero: true, max: 1, grid: { color: 'rgba(156, 92, 119, .12)' } }, x: { grid: { display: false } } }, plugins: { legend: { display: false } } }
        });
    }
});
