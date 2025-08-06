// Global variables to store data
let mid1Data = [];
let mid2Data = [];
let analysisResults = {};
let questionCount = 0;

// DOM elements
const pages = {
    home: document.getElementById('home-page'),
    upload: document.getElementById('upload-page'),
    results: document.getElementById('results-page'),
    charts: document.getElementById('charts-page')
};

const navLinks = document.querySelectorAll('.nav-link');
const getStartedBtn = document.getElementById('get-started-btn');
const mid1Btn = document.getElementById('mid1-btn');
const mid2Btn = document.getElementById('mid2-btn');
const mid1FileInput = document.getElementById('mid1-file');
const mid2FileInput = document.getElementById('mid2-file');
const mid1Filename = document.getElementById('mid1-filename');
const mid2Filename = document.getElementById('mid2-filename');
const mid1Progress = document.getElementById('mid1-progress');
const mid2Progress = document.getElementById('mid2-progress');
const analyzeBtn = document.getElementById('analyze-btn');
const uploadStatus = document.getElementById('upload-status');
const statusMessage = document.getElementById('status-message');
const mid1Container = document.getElementById('mid1-container');
const mid2Container = document.getElementById('mid2-container');

// Results page elements
const totalStudentsEl = document.getElementById('total-students');
const classAverageEl = document.getElementById('class-average');
const topPerformerEl = document.getElementById('top-performer');
const questionAnalysisBody = document.getElementById('question-analysis-body');
const studentPerformanceBody = document.getElementById('student-performance-body');
const downloadReportBtn = document.getElementById('download-report');

// Chart variables
let questionBarChart;
let performancePieChart;
let midComparisonChart;

// Initialize the app
document.addEventListener('DOMContentLoaded', () => {
    // Navigation
    navLinks.forEach(link => {
        link.addEventListener('click', (e) => {
            e.preventDefault();
            const page = link.getAttribute('data-page');
            showPage(page);
            
            // Update active state
            navLinks.forEach(navLink => navLink.classList.remove('active'));
            link.classList.add('active');
        });
    });
    
    // Get started button
    getStartedBtn.addEventListener('click', () => {
        showPage('upload');
        navLinks.forEach(navLink => navLink.classList.remove('active'));
        document.querySelector('.nav-link[data-page="upload"]').classList.add('active');
    });
    
    // File upload buttons
    mid1Btn.addEventListener('click', () => mid1FileInput.click());
    mid2Btn.addEventListener('click', () => mid2FileInput.click());
    
    // File input change handlers
    mid1FileInput.addEventListener('change', (e) => handleFileUpload(e, 'mid1'));
    mid2FileInput.addEventListener('change', (e) => handleFileUpload(e, 'mid2'));
    
    // Drag and drop for Mid 1
    mid1Container.addEventListener('dragover', (e) => {
        e.preventDefault();
        mid1Container.classList.add('drag-over');
    });
    
    mid1Container.addEventListener('dragleave', () => {
        mid1Container.classList.remove('drag-over');
    });
    
    mid1Container.addEventListener('drop', (e) => {
        e.preventDefault();
        mid1Container.classList.remove('drag-over');
        if (e.dataTransfer.files.length) {
            mid1FileInput.files = e.dataTransfer.files;
            handleFileUpload({ target: mid1FileInput }, 'mid1');
        }
    });
    
    // Drag and drop for Mid 2
    mid2Container.addEventListener('dragover', (e) => {
        e.preventDefault();
        mid2Container.classList.add('drag-over');
    });
    
    mid2Container.addEventListener('dragleave', () => {
        mid2Container.classList.remove('drag-over');
    });
    
    mid2Container.addEventListener('drop', (e) => {
        e.preventDefault();
        mid2Container.classList.remove('drag-over');
        if (e.dataTransfer.files.length) {
            mid2FileInput.files = e.dataTransfer.files;
            handleFileUpload({ target: mid2FileInput }, 'mid2');
        }
    });
    
    // Analyze button
    analyzeBtn.addEventListener('click', analyzeData);
    
    // Download report button
    downloadReportBtn.addEventListener('click', downloadReport);
    
    // Show home page by default
    showPage('home');
});

// Show the selected page
function showPage(page) {
    Object.values(pages).forEach(pageEl => pageEl.classList.add('hidden'));
    pages[page].classList.remove('hidden');
    
    // If showing charts page, render charts if data exists
    if (page === 'charts' && analysisResults.students) {
        renderCharts();
    }
}

// Handle file upload
function handleFileUpload(event, midType) {
    const file = event.target.files[0];
    if (!file) return;
    
    const filenameEl = midType === 'mid1' ? mid1Filename : mid2Filename;
    const progressEl = midType === 'mid1' ? mid1Progress : mid2Progress;
    const btnEl = midType === 'mid1' ? mid1Btn : mid2Btn;
    
    filenameEl.textContent = file.name;
    filenameEl.classList.remove('hidden');
    progressEl.classList.remove('hidden');
    btnEl.textContent = 'Change File';
    
    // Simulate upload progress
    let progress = 0;
    const progressInterval = setInterval(() => {
        progress += 10;
        progressEl.querySelector('.progress-bar').style.width = `${progress}%`;
        
        if (progress >= 100) {
            clearInterval(progressInterval);
            readExcelFile(file, midType);
        }
    }, 100);
}

// Read Excel file
function readExcelFile(file, midType) {
    const reader = new FileReader();
    
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        
        // Get the first worksheet
        const worksheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[worksheetName];
        
        // Convert to JSON
        const jsonData = XLSX.utils.sheet_to_json(worksheet);
        
        if (midType === 'mid1') {
            mid1Data = jsonData;
        } else {
            mid2Data = jsonData;
        }
        
        // Update status
        statusMessage.textContent = `${midType.toUpperCase()} file loaded successfully with ${jsonData.length} records`;
        uploadStatus.classList.remove('hidden');
        
        // Enable analyze button if both files are loaded
        if (mid1Data.length > 0 && mid2Data.length > 0) {
            analyzeBtn.disabled = false;
        }
    };
    
    reader.readAsArrayBuffer(file);
}

// Analyze the data
function analyzeData() {
    // Validate data
    if (mid1Data.length === 0 || mid2Data.length === 0) {
        statusMessage.textContent = "Please upload both Mid 1 and Mid 2 files before analyzing";
        uploadStatus.classList.remove('hidden');
        return;
    }
    
    // Determine question count (assuming first student has all questions)
    const firstStudentMid1 = mid1Data[0];
    const firstStudentMid2 = mid2Data[0];
    
    // Find all question columns (Q1, Q2, etc.)
    const mid1Questions = Object.keys(firstStudentMid1).filter(key => key.startsWith('Q') || key.startsWith('q'));
    const mid2Questions = Object.keys(firstStudentMid2).filter(key => key.startsWith('Q') || key.startsWith('q'));
    
    questionCount = Math.min(mid1Questions.length, mid2Questions.length, 6); // Max 6 questions
    
    // Process each student
    const students = [];
    const questionAverages = Array(questionCount).fill(0);
    const questionMaxScores = Array(questionCount).fill(0);
    
    // Match students by name (assuming 'Student Name' column exists)
    const nameKey = Object.keys(mid1Data[0]).find(key => 
        key.toLowerCase().includes('name') || key.toLowerCase().includes('student')
    );
    
    if (!nameKey) {
        statusMessage.textContent = "Error: Could not find student name column in the data";
        uploadStatus.classList.remove('hidden');
        return;
    }
    
    // Process each student in Mid 1 data
    mid1Data.forEach(mid1Student => {
        const studentName = mid1Student[nameKey];
        const mid2Student = mid2Data.find(s => s[nameKey] === studentName);
        
        if (!mid2Student) {
            console.warn(`No matching student found in Mid 2 for: ${studentName}`);
            return;
        }
        
        // Calculate scores for each question
        const mid1Scores = [];
        const mid2Scores = [];
        let mid1Total = 0;
        let mid2Total = 0;
        
        for (let i = 0; i < questionCount; i++) {
            const qKey = `Q${i+1}`;
            const mid1Score = parseFloat(mid1Student[qKey]) || 0;
            const mid2Score = parseFloat(mid2Student[qKey]) || 0;
            
            mid1Scores.push(mid1Score);
            mid2Scores.push(mid2Score);
            
            mid1Total += mid1Score;
            mid2Total += mid2Score;
            
            // Accumulate for question averages
            questionAverages[i] += (mid1Score + mid2Score) / 2;
            questionMaxScores[i] = Math.max(questionMaxScores[i], mid1Score, mid2Score);
        }
        
        // Calculate final score (70% from better mid, 30% from other)
        let finalScore;
        let betterMid;
        
        if (mid1Total >= mid2Total) {
            betterMid = 'Mid 1';
            finalScore = (mid1Total * 0.7) + (mid2Total * 0.3);
        } else {
            betterMid = 'Mid 2';
            finalScore = (mid2Total * 0.7) + (mid1Total * 0.3);
        }
        
        // Determine performance category
        const performance = getPerformanceCategory(finalScore / (questionCount * 12));
        
        students.push({
            name: studentName,
            mid1: mid1Total,
            mid2: mid2Total,
            finalScore: finalScore,
            performance: performance,
            betterMid: betterMid,
            mid1Scores: mid1Scores,
            mid2Scores: mid2Scores
        });
    });
    
    // Calculate question averages
    for (let i = 0; i < questionCount; i++) {
        questionAverages[i] = questionAverages[i] / students.length;
    }
    
    // Calculate class average
    const classAverage = students.reduce((sum, student) => sum + student.finalScore, 0) / students.length;
    
    // Find top performer
    const topPerformer = students.reduce((top, student) => 
        student.finalScore > top.finalScore ? student : top, students[0]);
    
    // Store results
    analysisResults = {
        students: students,
        questionAverages: questionAverages,
        questionMaxScores: questionMaxScores,
        classAverage: classAverage,
        topPerformer: topPerformer,
        questionCount: questionCount
    };
    
    // Update UI
    updateResultsPage();
    
    // Show results page
    showPage('results');
}

// Get performance category based on percentage
function getPerformanceCategory(percentage) {
    if (percentage >= 0.8) return 'High';
    if (percentage >= 0.5) return 'Medium';
    return 'Low';
}

// Update results page with data
function updateResultsPage() {
    const { students, questionAverages, questionMaxScores, classAverage, topPerformer, questionCount } = analysisResults;
    
    // Update summary
    totalStudentsEl.textContent = students.length;
    classAverageEl.textContent = classAverage.toFixed(2);
    topPerformerEl.textContent = `${topPerformer.name} (${topPerformer.finalScore.toFixed(2)})`;
    
    // Update question analysis table
    questionAnalysisBody.innerHTML = '';
    for (let i = 0; i < questionCount; i++) {
        const avg = questionAverages[i];
        const max = questionMaxScores[i];
        const performance = getPerformanceCategory(avg / 12);
        
        const row = document.createElement('tr');
        row.innerHTML = `
            <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">Q${i+1}</td>
            <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${avg.toFixed(2)}</td>
            <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${max.toFixed(2)}</td>
            <td class="px-6 py-4 whitespace-nowrap">
                <span class="px-2 inline-flex text-xs leading-5 font-semibold rounded-full 
                    ${performance === 'High' ? 'bg-green-100 text-green-800' : 
                      performance === 'Medium' ? 'bg-yellow-100 text-yellow-800' : 
                      'bg-red-100 text-red-800'}">
                    ${performance}
                </span>
            </td>
        `;
        questionAnalysisBody.appendChild(row);
    }
    
    // Update student performance table
    studentPerformanceBody.innerHTML = '';
    students.forEach(student => {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${student.name}</td>
            <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${student.mid1.toFixed(2)}</td>
            <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${student.mid2.toFixed(2)}</td>
            <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${student.finalScore.toFixed(2)}</td>
            <td class="px-6 py-4 whitespace-nowrap">
                <span class="px-2 inline-flex text-xs leading-5 font-semibold rounded-full 
                    ${student.performance === 'High' ? 'bg-green-100 text-green-800' : 
                      student.performance === 'Medium' ? 'bg-yellow-100 text-yellow-800' : 
                      'bg-red-100 text-red-800'}">
                    ${student.performance}
                </span>
            </td>
        `;
        studentPerformanceBody.appendChild(row);
    });
}

// Render charts on charts page
function renderCharts() {
    const { students, questionAverages, classAverage, questionCount } = analysisResults;
    
    // Destroy existing charts if they exist
    if (questionBarChart) questionBarChart.destroy();
    if (performancePieChart) performancePieChart.destroy();
    if (midComparisonChart) midComparisonChart.destroy();
    
    // Question-wise average bar chart
    const questionCtx = document.getElementById('question-bar-chart').getContext('2d');
    questionBarChart = new Chart(questionCtx, {
        type: 'bar',
        data: {
            labels: Array.from({ length: questionCount }, (_, i) => `Q${i+1}`),
            datasets: [{
                label: 'Average Score',
                data: questionAverages,
                backgroundColor: 'rgba(79, 70, 229, 0.7)',
                borderColor: 'rgba(79, 70, 229, 1)',
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            scales: {
                y: {
                    beginAtZero: true,
                    max: 12,
                    title: {
                        display: true,
                        text: 'Average Score'
                    }
                },
                x: {
                    title: {
                        display: true,
                        text: 'Questions'
                    }
                }
            },
            plugins: {
                title: {
                    display: true,
                    text: 'Average Scores by Question (Max 12)'
                }
            }
        }
    });
    
    // Performance distribution pie chart
    const performanceCounts = students.reduce((acc, student) => {
        acc[student.performance] = (acc[student.performance] || 0) + 1;
        return acc;
    }, {});
    
    const performanceCtx = document.getElementById('performance-pie-chart').getContext('2d');
    performancePieChart = new Chart(performanceCtx, {
        type: 'pie',
        data: {
            labels: ['High', 'Medium', 'Low'],
            datasets: [{
                data: [performanceCounts.High || 0, performanceCounts.Medium || 0, performanceCounts.Low || 0],
                backgroundColor: [
                    'rgba(74, 222, 128, 0.7)',
                    'rgba(250, 204, 21, 0.7)',
                    'rgba(248, 113, 113, 0.7)'
                ],
                borderColor: [
                    'rgba(74, 222, 128, 1)',
                    'rgba(250, 204, 21, 1)',
                    'rgba(248, 113, 113, 1)'
                ],
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            plugins: {
                title: {
                    display: true,
                    text: 'Performance Distribution'
                },
                legend: {
                    position: 'right'
                }
            }
        }
    });
    
    // Midterm comparison chart
    const midComparisonCtx = document.getElementById('mid-comparison-chart').getContext('2d');
    
    // Get top 10 students for better visualization
    const sortedStudents = [...students].sort((a, b) => b.finalScore - a.finalScore).slice(0, 10);
    
    midComparisonChart = new Chart(midComparisonCtx, {
        type: 'bar',
        data: {
            labels: sortedStudents.map(s => s.name),
            datasets: [
                {
                    label: 'Mid 1',
                    data: sortedStudents.map(s => s.mid1),
                    backgroundColor: 'rgba(99, 102, 241, 0.7)',
                    borderColor: 'rgba(99, 102, 241, 1)',
                    borderWidth: 1
                },
                {
                    label: 'Mid 2',
                    data: sortedStudents.map(s => s.mid2),
                    backgroundColor: 'rgba(244, 114, 182, 0.7)',
                    borderColor: 'rgba(244, 114, 182, 1)',
                    borderWidth: 1
                },
                {
                    label: 'Final Score',
                    data: sortedStudents.map(s => s.finalScore),
                    backgroundColor: 'rgba(16, 185, 129, 0.7)',
                    borderColor: 'rgba(16, 185, 129, 1)',
                    borderWidth: 1,
                    type: 'line',
                    fill: false
                }
            ]
        },
        options: {
            responsive: true,
            scales: {
                y: {
                    beginAtZero: true,
                    title: {
                        display: true,
                        text: 'Scores'
                    }
                },
                x: {
                    title: {
                        display: true,
                        text: 'Students'
                    }
                }
            },
            plugins: {
                title: {
                    display: true,
                    text: 'Midterm Comparison (Top 10 Students)'
                }
            }
        }
    });
}

// Download report as CSV
function downloadReport() {
    if (!analysisResults.students) return;
    
    const { students, questionAverages, questionMaxScores, classAverage, questionCount } = analysisResults;
    
    // Create CSV content
    let csvContent = "data:text/csv;charset=utf-8,";
    
    // Add header
    csvContent += "Student Name,Mid 1 Score,Mid 2 Score,Final Score,Performance\n";
    
    // Add student data
    students.forEach(student => {
        csvContent += `${student.name},${student.mid1.toFixed(2)},${student.mid2.toFixed(2)},${student.finalScore.toFixed(2)},${student.performance}\n`;
    });
    
    // Add summary
    csvContent += "\nSummary\n";
    csvContent += `Total Students,${students.length}\n`;
    csvContent += `Class Average,${classAverage.toFixed(2)}\n`;
    csvContent += `Top Performer,${analysisResults.topPerformer.name} (${analysisResults.topPerformer.finalScore.toFixed(2)})\n`;
    
    // Add question analysis
    csvContent += "\nQuestion Analysis\n";
    csvContent += "Question,Average Score,Max Score,Performance\n";
    for (let i = 0; i < questionCount; i++) {
        const performance = getPerformanceCategory(questionAverages[i] / 12);
        csvContent += `Q${i+1},${questionAverages[i].toFixed(2)},${questionMaxScores[i].toFixed(2)},${performance}\n`;
    }
    
    // Create download link
    const encodedUri = encodeURI(csvContent);
    const link = document.createElement("a");
    link.setAttribute("href", encodedUri);
    link.setAttribute("download", "student_assessment_report.csv");
    document.body.appendChild(link);
    
    // Trigger download
    link.click();
    
    // Clean up
    document.body.removeChild(link);
}
