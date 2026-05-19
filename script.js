// Global variable to store the parsed Excel data
let excelData = null;

// DOM Elements
const examNumberInput = document.getElementById('examNumber');
const searchBtn = document.getElementById('searchBtn');
const loadingIndicator = document.getElementById('loadingIndicator');
const resultsContainer = document.getElementById('resultsContainer');
const errorContainer = document.getElementById('errorContainer');
const newSearchBtn = document.getElementById('newSearchBtn');
const retryBtn = document.getElementById('retryBtn');

// Event Listeners
searchBtn.addEventListener('click', handleSearch);
examNumberInput.addEventListener('keypress', (e) => {
    if (e.key === 'Enter') {
        handleSearch();
    }
});
newSearchBtn.addEventListener('click', resetSearch);
retryBtn.addEventListener('click', resetSearch);

// Initialize: Load Excel file on page load
document.addEventListener('DOMContentLoaded', loadExcelFile);

/**
 * Load and parse the Excel file using SheetJS
 */
async function loadExcelFile() {
    try {
        loadingIndicator.classList.remove('hidden');
        
        // Fetch the Excel file
        const response = await fetch('results.xlsx');
        if (!response.ok) {
            throw new Error('فشل في تحميل ملف البيانات. تأكد من وجود ملف results.xlsx في نفس المجلد.');
        }

        const arrayBuffer = await response.arrayBuffer();
        
        // Parse the Excel file using SheetJS
        const workbook = XLSX.read(arrayBuffer, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        
        // Convert to JSON format
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        
        // Parse the data into a structured format
        excelData = parseExcelData(jsonData);
        
        loadingIndicator.classList.add('hidden');
        console.log('تم تحميل البيانات بنجاح:', excelData);
    } catch (error) {
        loadingIndicator.classList.add('hidden');
        console.error('خطأ في تحميل الملف:', error);
        showError('حدث خطأ في تحميل البيانات. ' + error.message);
    }
}

/**
 * Parse Excel data into a structured format
 * @param {Array} jsonData - Raw data from Excel
 * @returns {Array} - Parsed student data
 */
function parseExcelData(jsonData) {
    if (!jsonData || jsonData.length < 2) {
        throw new Error('ملف البيانات فارغ أو غير صحيح');
    }

    const students = [];
    
    // Skip the header row (row 0) and process student data
    for (let i = 1; i < jsonData.length; i++) {
        const row = jsonData[i];
        
        // Check if row has at least exam number and name
        if (!row[0] || !row[1]) {
            continue; // Skip empty rows
        }

        const examNumber = String(row[0]).trim();
        const studentName = String(row[1]).trim();
        
        // Parse subjects (starting from column 2, in groups of 3: subject, grade, result)
        const subjects = [];
        for (let j = 2; j < row.length; j += 3) {
            const subjectName = row[j];
            const grade = row[j + 1];
            const result = row[j + 2];
            
            // Only add if subject name exists
            if (subjectName && subjectName.toString().trim()) {
                subjects.push({
                    name: String(subjectName).trim(),
                    grade: grade !== undefined && grade !== '' ? grade : 'N/A',
                    result: String(result || '').trim().toLowerCase()
                });
            }
        }

        students.push({
            examNumber: examNumber,
            name: studentName,
            subjects: subjects
        });
    }

    return students;
}

/**
 * Handle search button click
 */
function handleSearch() {
    const examNumber = examNumberInput.value.trim();
    
    if (!examNumber) {
        showError('الرجاء إدخال رقم امتحاني');
        return;
    }

    if (!excelData) {
        showError('لم يتم تحميل البيانات بعد. حاول مجدداً');
        return;
    }

    // Search for the student
    const student = excelData.find(s => s.examNumber === examNumber);

    if (student) {
        displayResults(student);
    } else {
        showError('الرقم الامتحاني غير موجود، تأكد من الرقم وحاول مجدداً');
    }
}

/**
 * Display search results
 * @param {Object} student - Student object containing exam number, name, and subjects
 */
function displayResults(student) {
    // Hide error container
    errorContainer.classList.add('hidden');
    
    // Display student information
    document.getElementById('studentName').textContent = student.name;
    document.getElementById('displayExamNumber').textContent = student.examNumber;
    
    // Build the results table
    const tableBody = document.getElementById('tableBody');
    tableBody.innerHTML = '';
    
    let passedCount = 0;
    let failedCount = 0;
    
    student.subjects.forEach(subject => {
        const row = document.createElement('tr');
        
        // Determine if passed or failed
        const isPassed = subject.result === 'ناجح';
        if (isPassed) {
            passedCount++;
            row.classList.add('passed');
        } else if (subject.result === 'راسب') {
            failedCount++;
            row.classList.add('failed');
        }
        
        // Create badge for result
        const resultBadge = document.createElement('span');
        resultBadge.className = `result-badge ${isPassed ? 'passed' : 'failed'}`;
        resultBadge.textContent = subject.result;
        
        // Create cells
        const subjectCell = document.createElement('td');
        subjectCell.textContent = subject.name;
        
        const gradeCell = document.createElement('td');
        gradeCell.textContent = subject.grade;
        
        const resultCell = document.createElement('td');
        resultCell.appendChild(resultBadge);
        
        // Add cells to row
        row.appendChild(subjectCell);
        row.appendChild(gradeCell);
        row.appendChild(resultCell);
        
        tableBody.appendChild(row);
    });
    
    // Update summary statistics
    document.getElementById('totalSubjects').textContent = student.subjects.length;
    document.getElementById('passedCount').textContent = passedCount;
    document.getElementById('failedCount').textContent = failedCount;
    
    // Show results container
    resultsContainer.classList.remove('hidden');
    
    // Scroll to results
    setTimeout(() => {
        resultsContainer.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 100);
}

/**
 * Show error message
 * @param {string} message - Error message to display
 */
function showError(message) {
    resultsContainer.classList.add('hidden');
    document.getElementById('errorMessage').textContent = message;
    errorContainer.classList.remove('hidden');
    
    // Scroll to error
    setTimeout(() => {
        errorContainer.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 100);
}

/**
 * Reset search form
 */
function resetSearch() {
    examNumberInput.value = '';
    resultsContainer.classList.add('hidden');
    errorContainer.classList.add('hidden');
    examNumberInput.focus();
}
