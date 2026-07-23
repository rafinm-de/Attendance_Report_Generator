// Global variables
let pieChart = null;
let barChart = null;
let currentData = null;

// DOM Elements
const uploadForm = document.getElementById('uploadForm');
const fileInput = document.getElementById('fileInput');
const dropZone = document.getElementById('dropZone');
const uploadBtn = document.getElementById('uploadBtn');
const btnText = document.querySelector('.btn-text');
const btnLoader = document.querySelector('.btn-loader');
const errorMessage = document.getElementById('errorMessage');
const resultsSection = document.getElementById('resultsSection');
const downloadExcel = document.getElementById('downloadExcel');
const downloadPdf = document.getElementById('downloadPdf');

// Event Listeners
document.addEventListener('DOMContentLoaded', function() {
    setupFileUpload();
    setupDownloadButtons();
});

function setupFileUpload() {
    // Click to upload
    dropZone.addEventListener('click', () => fileInput.click());
    
    // Drag and drop
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('dragover');
    });
    
    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('dragover');
    });
    
    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('dragover');
        
        const files = e.dataTransfer.files;
        if (files.length > 0) {
            fileInput.files = files;
            updateDropZoneText(files[0].name);
        }
    });
    
    // File input change
    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            updateDropZoneText(e.target.files[0].name);
        }
    });
    
    // Form submission
    uploadForm.addEventListener('submit', handleUpload);
}

function updateDropZoneText(filename) {
    const uploadText = document.querySelector('.upload-text');
    const uploadSubtext = document.querySelector('.upload-subtext');
    
    uploadText.textContent = filename;
    uploadSubtext.textContent = 'File selected';
}

async function handleUpload(e) {
    e.preventDefault();
    
    const file = fileInput.files[0];
    if (!file) {
        showError('Please select a file to upload');
        return;
    }
    
    // Show loading state
    setLoading(true);
    hideError();
    resultsSection.classList.add('hidden');
    
    const formData = new FormData();
    formData.append('file', file);
    formData.append('organization_name', document.getElementById('organization_name').value);
    
    try {
        const response = await fetch('/upload', {
            method: 'POST',
            body: formData
        });
        
        const data = await response.json();
        
        if (response.ok && data.success) {
            currentData = data;
            displayResults(data);
        } else {
            showError(data.error || 'Error processing file');
        }
    } catch (error) {
        showError('Network error. Please try again.');
        console.error('Error:', error);
    } finally {
        setLoading(false);
    }
}

function setLoading(isLoading) {
    uploadBtn.disabled = isLoading;
    if (isLoading) {
        btnText.classList.add('hidden');
        btnLoader.classList.remove('hidden');
    } else {
        btnText.classList.remove('hidden');
        btnLoader.classList.add('hidden');
    }
}

function showError(message) {
    errorMessage.textContent = message;
    errorMessage.classList.remove('hidden');
}

function hideError() {
    errorMessage.classList.add('hidden');
}

function displayResults(data) {
    // Update summary cards
    document.getElementById('totalStudents').textContent = data.summary.total_students;
    document.getElementById('averageAttendance').textContent = data.summary.average_attendance + '%';
    document.getElementById('below75').textContent = data.summary.students_below_75;
    document.getElementById('highestAttendance').textContent = data.summary.highest_attendance + '%';
    
    // Update AI analysis
    document.getElementById('aiAnalysis').textContent = data.ai_analysis;
    
    // Populate table
    populateStudentTable(data.student_stats, data.personalized_remarks);
    
    // Generate charts
    generateCharts(data.student_stats);
    
    // Show results section
    resultsSection.classList.remove('hidden');
    
    // Scroll to results
    resultsSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function populateStudentTable(studentStats, personalizedRemarks) {
    const tbody = document.getElementById('studentTableBody');
    tbody.innerHTML = '';
    
    studentStats.forEach(student => {
        const row = document.createElement('tr');
        
        const remarkClass = getRemarkClass(student.Remark);
        
        row.innerHTML = `
            <td>${student['Student ID']}</td>
            <td>${student['Student Name']}</td>
            <td>${student.Present}</td>
            <td>${student.Absent}</td>
            <td><strong>${student['Attendance %']}%</strong></td>
            <td><span class="remark-badge ${remarkClass}">${student.Remark}</span></td>
            <td><span class="ai-remark">${personalizedRemarks[student['Student Name']] || 'N/A'}</span></td>
        `;
        
        tbody.appendChild(row);
    });
}

function getRemarkClass(remark) {
    switch (remark) {
        case 'Excellent':
            return 'remark-excellent';
        case 'Good':
            return 'remark-good';
        case 'Eligible':
            return 'remark-eligible';
        case 'Short Attendance':
            return 'remark-short';
        default:
            return '';
    }
}

function generateCharts(studentStats) {
    // Destroy existing charts
    if (pieChart) pieChart.destroy();
    if (barChart) barChart.destroy();
    
    // Prepare data for pie chart (attendance distribution)
    const remarkCounts = {
        'Excellent': 0,
        'Good': 0,
        'Eligible': 0,
        'Short Attendance': 0
    };
    
    studentStats.forEach(student => {
        remarkCounts[student.Remark]++;
    });
    
    // Pie Chart
    const pieCtx = document.getElementById('pieChart').getContext('2d');
    pieChart = new Chart(pieCtx, {
        type: 'pie',
        data: {
            labels: Object.keys(remarkCounts),
            datasets: [{
                data: Object.values(remarkCounts),
                backgroundColor: [
                    '#28a745',
                    '#ffc107',
                    '#17a2b8',
                    '#dc3545'
                ],
                borderWidth: 2,
                borderColor: '#fff'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: true,
            plugins: {
                legend: {
                    position: 'bottom',
                    labels: {
                        padding: 20,
                        font: {
                            size: 12
                        }
                    }
                },
                tooltip: {
                    callbacks: {
                        label: function(context) {
                            const total = context.dataset.data.reduce((a, b) => a + b, 0);
                            const percentage = ((context.parsed / total) * 100).toFixed(1);
                            return `${context.label}: ${context.parsed} (${percentage}%)`;
                        }
                    }
                }
            }
        }
    });
    
    // Bar Chart (attendance by student)
    const sortedStudents = [...studentStats].sort((a, b) => b['Attendance %'] - a['Attendance %']);
    const barCtx = document.getElementById('barChart').getContext('2d');
    
    barChart = new Chart(barCtx, {
        type: 'bar',
        data: {
            labels: sortedStudents.map(s => s['Student Name']),
            datasets: [{
                label: 'Attendance %',
                data: sortedStudents.map(s => s['Attendance %']),
                backgroundColor: sortedStudents.map(s => {
                    if (s['Attendance %'] >= 95) return '#28a745';
                    if (s['Attendance %'] >= 80) return '#ffc107';
                    if (s['Attendance %'] >= 75) return '#17a2b8';
                    return '#dc3545';
                }),
                borderWidth: 1,
                borderRadius: 5
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: true,
            plugins: {
                legend: {
                    display: false
                },
                tooltip: {
                    callbacks: {
                        label: function(context) {
                            return `Attendance: ${context.parsed.y}%`;
                        }
                    }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    max: 100,
                    ticks: {
                        callback: function(value) {
                            return value + '%';
                        }
                    },
                    title: {
                        display: true,
                        text: 'Attendance Percentage'
                    }
                },
                x: {
                    ticks: {
                        maxRotation: 45,
                        minRotation: 45
                    }
                }
            }
        }
    });
}

function setupDownloadButtons() {
    downloadExcel.addEventListener('click', () => {
        if (currentData && currentData.excel_filename) {
            window.location.href = `/download/${currentData.excel_filename}`;
        }
    });
    
    downloadPdf.addEventListener('click', () => {
        if (currentData && currentData.pdf_filename) {
            window.location.href = `/download/${currentData.pdf_filename}`;
        }
    });
}

// Utility function to format numbers
function formatNumber(num) {
    return new Intl.NumberFormat('en-US').format(num);
}

// Utility function to format percentage
function formatPercentage(num) {
    return num.toFixed(2) + '%';
}
