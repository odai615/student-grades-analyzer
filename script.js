let allGrades = [];

function addIndividualGrade() {
    const nameInput = document.getElementById('studentName');
    const gradeInput = document.getElementById('studentGrade');
    const studentName = nameInput.value.trim();
    const studentGrade = parseFloat(gradeInput.value);

    if (studentName === "" || isNaN(studentGrade) || studentGrade < 0 || studentGrade > 100) {
        alert('الرجاء إدخال اسم صحيح ودرجة بين 0 و 100.');
        return;
    }

    allGrades.push({ name: studentName, grade: studentGrade });
    renderIndividualGrades();
    analyzeAndDisplayResults();
    
    nameInput.value = '';
    gradeInput.value = '';
}

function renderIndividualGrades() {
    const listDiv = document.getElementById('individualGradesList');
    listDiv.innerHTML = '<h3>الدرجات المضافة:</h3>';
    if (allGrades.length === 0) {
        listDiv.innerHTML += '<p>لم يتم إضافة درجات فردية بعد.</p>';
        return;
    }
    allGrades.forEach(student => {
        listDiv.innerHTML += `<p>${student.name}: ${student.grade}</p>`;
    });
}

function processUploadedFile() {
    const fileInput = document.getElementById('fileInput');
    const file = fileInput.files[0];

    if (!file) {
        alert('الرجاء اختيار ملف لتحليله.');
        return;
    }

    const reader = new FileReader();

    reader.onload = function(e) {
        const data = e.target.result;
        let workbook;

        try {
            if (file.name.endsWith('.csv')) {
                const rows = data.split('\n').map(row => row.split(',').map(cell => cell.trim()));
                const headers = rows[0];
                const gradeIndex = headers.findIndex(h => h.includes('درجة') || h.toLowerCase().includes('grade'));
                const nameIndex = headers.findIndex(h => h.includes('اسم') || h.toLowerCase().includes('name'));

                if (gradeIndex === -1) {
                    alert('لم يتم العثور على عمود "الدرجة". الرجاء التأكد من وجوده.');
                    return;
                }

                const csvGrades = rows.slice(1).map(row => ({
                    name: nameIndex !== -1 ? row[nameIndex] : 'طالب غير مسمى',
                    grade: parseFloat(row[gradeIndex])
                })).filter(s => !isNaN(s.grade) && s.grade >= 0 && s.grade <= 100);

                allGrades = [...allGrades, ...csvGrades];
            } else {
                workbook = XLSX.read(data, { type: 'binary' });
                const sheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[sheetName];
                const jsonGrades = XLSX.utils.sheet_to_json(worksheet);

                const excelGrades = jsonGrades.map(row => ({
                    name: row['اسم الطالب'] || row['Name'] || 'طالب غير مسمى',
                    grade: parseFloat(row['الدرجة']) || parseFloat(row['Grade'])
                })).filter(s => !isNaN(s.grade) && s.grade >= 0 && s.grade <= 100);

                allGrades = [...allGrades, ...excelGrades];
            }
            
            analyzeAndDisplayResults();
        } catch (error) {
            alert('حدث خطأ أثناء معالجة الملف. الرجاء التأكد من صحة التنسيق (CSV أو Excel).');
            console.error(error);
        }
    };

    if (file.name.endsWith('.csv')) {
        reader.readAsText(file);
    } else {
        reader.readAsBinaryString(file);
    }
}

function analyzeAndDisplayResults() {
    const resultsSummaryDiv = document.getElementById('resultsSummary');
    const gradesOnly = allGrades.map(s => s.grade);

    if (gradesOnly.length === 0) {
        resultsSummaryDiv.innerHTML = '<p>لا توجد بيانات لتحليلها بعد.</p>';
        updateChart([]);
        return;
    }

    const sum = gradesOnly.reduce((a, b) => a + b, 0);
    const average = sum / gradesOnly.length;
    const maxGrade = Math.max(...gradesOnly);
    const minGrade = Math.min(...gradesOnly);

    const sortedGrades = [...gradesOnly].sort((a, b) => a - b);
    let median;
    if (sortedGrades.length % 2 === 0) {
        median = (sortedGrades[sortedGrades.length / 2 - 1] + sortedGrades[sortedGrades.length / 2]) / 2;
    } else {
        median = sortedGrades[Math.floor(sortedGrades.length / 2)];
    }

    resultsSummaryDiv.innerHTML = `
        <p><strong>عدد الطلاب:</strong> ${gradesOnly.length}</p>
        <p><strong>متوسط الدرجات:</strong> ${average.toFixed(2)}</p>
        <p><strong>أعلى درجة:</strong> ${maxGrade}</p>
        <p><strong>أدنى درجة:</strong> ${minGrade}</p>
        <p><strong>الوسيط:</strong> ${median.toFixed(2)}</p>
    `;

    updateChart(gradesOnly);
}

let gradesChartInstance;
function updateChart(grades) {
    const ctx = document.getElementById('gradesChart').getContext('2d');

    if (gradesChartInstance) {
        gradesChartInstance.destroy();
    }

    const gradeRanges = {
        '0-49 (راسب)': 0, '50-64 (مقبول)': 0, '65-74 (جيد)': 0, '75-84 (جيد جداً)': 0, '85-100 (ممتاز)': 0
    };
    grades.forEach(grade => {
        if (grade >= 0 && grade <= 49) gradeRanges['0-49 (راسب)']++;
        else if (grade >= 50 && grade <= 64) gradeRanges['50-64 (مقبول)']++;
        else if (grade >= 65 && grade <= 74) gradeRanges['65-74 (جيد)']++;
        else if (grade >= 75 && grade <= 84) gradeRanges['75-84 (جيد جداً)']++;
        else if (grade >= 85 && grade <= 100) gradeRanges['85-100 (ممتاز)']++;
    });

    gradesChartInstance = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: Object.keys(gradeRanges),
            datasets: [{
                label: 'عدد الطلاب',
                data: Object.values(gradeRanges),
                backgroundColor: ['rgba(255, 99, 132, 0.7)', 'rgba(255, 159, 64, 0.7)', 'rgba(255, 205, 86, 0.7)', 'rgba(75, 192, 192, 0.7)', 'rgba(54, 162, 235, 0.7)'],
                borderColor: ['rgba(255, 99, 132, 1)', 'rgba(255, 159, 64, 1)', 'rgba(255, 205, 86, 1)', 'rgba(75, 192, 192, 1)', 'rgba(54, 162, 235, 1)'],
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            scales: {
                y: { beginAtZero: true, title: { display: true, text: 'عدد الطلاب' } },
                x: { title: { display: true, text: 'فئة الدرجة' } }
            }
        }
    });
}

function downloadResults() {
    if (allGrades.length === 0) {
        alert('لا توجد بيانات لتحميل تقرير.');
        return;
    }
    let reportContent = "تقرير تحليل درجات الطلاب\n\n";
    reportContent += "==================================\n";
    reportContent += document.getElementById('resultsSummary').innerText + "\n";
    reportContent += "==================================\n";
    reportContent += "الدرجات الفردية:\n";
    allGrades.forEach(student => {
        reportContent += `الاسم: ${student.name}, الدرجة: ${student.grade}\n`;
    });
    const blob = new Blob([reportContent], { type: 'text/plain;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'تقرير_درجات_الطلاب.txt';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(a.href);
}
document.addEventListener('DOMContentLoaded', () => {
    analyzeAndDisplayResults();
});