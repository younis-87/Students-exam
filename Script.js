// متغير لتخزين بيانات الإكسل بعد أول تحميل
let excelData = null;

// عدد الأعمدة لكل مادة: (اسم المادة، العلامة، النتيجة)
const SUBJECT_GROUP_SIZE = 3;
// أقصى عدد مواد
const MAX_SUBJECTS = 10;

// تحميل ملف الإكسل عند فتح الصفحة لأول مرة
window.addEventListener('DOMContentLoaded', () => {
    loadExcelFile();

    const searchBtn = document.getElementById('searchBtn');
    searchBtn.addEventListener('click', handleSearch);

    // السماح بالضغط على Enter داخل حقل الإدخال
    document.getElementById('examNumber').addEventListener('keyup', (e) => {
        if (e.key === 'Enter') {
            handleSearch();
        }
    });
});

// دالة تحميل ملف results.xlsx
function loadExcelFile() {
    fetch('results.xlsx')
        .then(response => {
            if (!response.ok) {
                throw new Error('تعذر تحميل ملف النتائج');
            }
            return response.arrayBuffer();
        })
        .then(data => {
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];

            // تحويل الورقة إلى مصفوفة من الصفوف (كل صف مصفوفة قيم)
            excelData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

            // excelData[0] هو صف العناوين
        })
        .catch(error => {
            console.error(error);
            showMessage('حدث خطأ أثناء تحميل ملف النتائج. تواصل مع مسؤول النظام.', true);
        });
}

// دالة معالجة البحث
function handleSearch() {
    const examNumberInput = document.getElementById('examNumber');
    const examNumber = examNumberInput.value.trim();
    clearMessage();
    hideResultSection();

    if (!examNumber) {
        showMessage('الرجاء إدخال الرقم الامتحاني.', true);
        return;
    }

    if (!excelData) {
        showMessage('ملف النتائج لم يُحمّل بعد. أعد تحميل الصفحة وحاول مرة أخرى.', true);
        return;
    }

    // البحث في الصفوف (ابتداءً من الصف الثاني لأن الأول عناوين)
    let foundRow = null;
    for (let i = 1; i < excelData.length; i++) {
        const row = excelData[i];
        const rowExamNumber = row[0] !== undefined ? String(row[0]).trim() : '';
        if (rowExamNumber === examNumber) {
            foundRow = row;
            break;
        }
    }

    if (!foundRow) {
        showMessage('الرقم الامتحاني غير موجود، تأكد من الرقم وحاول مجدداً.', true);
        return;
    }

    displayResult(foundRow);
}

// عرض نتيجة الطالب
function displayResult(row) {
    const studentNameSpan = document.getElementById('studentName');
    const tableBody = document.querySelector('#resultsTable tbody');

    // مسح أي بيانات سابقة
    studentNameSpan.textContent = '';
    tableBody.innerHTML = '';

    // العمود B: اسم الطالب
    const studentName = row[1] || '';
    studentNameSpan.textContent = studentName;

    // بدءاً من العمود C (index = 2) حتى نهاية المواد
    // كل مادة: [اسم المادة, العلامة, النتيجة]
    for (let i = 0; i < MAX_SUBJECTS; i++) {
        const baseIndex = 2 + i * SUBJECT_GROUP_SIZE;
        const subjectName = row[baseIndex];
        const mark = row[baseIndex + 1];
        const result = row[baseIndex + 2];

        // إذا لا يوجد اسم مادة، نتوقف عن إضافة هذه المادة
        if (!subjectName) {
            continue;
        }

        const tr = document.createElement('tr');

        // تلوين الصف حسب النتيجة
        const resultText = result ? String(result).trim() : '';
        if (resultText === 'ناجح') {
            tr.classList.add('success-row');
        } else if (resultText === 'راسب') {
            tr.classList.add('fail-row');
        }

        const tdSubject = document.createElement('td');
        tdSubject.textContent = subjectName;

        const tdMark = document.createElement('td');
        tdMark.textContent = mark !== undefined ? mark : '';

        const tdResult = document.createElement('td');
        tdResult.textContent = resultText;

        tr.appendChild(tdSubject);
        tr.appendChild(tdMark);
        tr.appendChild(tdResult);

        tableBody.appendChild(tr);
    }

    showResultSection();
}

// رسائل واجهة المستخدم
function showMessage(text, isError = false) {
    const msg = document.getElementById('message');
    msg.textContent = text;
    msg.style.color = isError ? '#b91c1c' : '#065f46';
}

function clearMessage() {
    const msg = document.getElementById('message');
    msg.textContent = '';
}

function showResultSection() {
    document.getElementById('resultSection').classList.remove('hidden');
}

function hideResultSection() {
    document.getElementById('resultSection').classList.add('hidden');
}