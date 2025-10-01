# AMER-ELAYAN
AMER TAX 2025
<!DOCTYPE html>
<html lang="ar">
<head>
<meta charset="UTF-8">
<title>حساب ضريبة الدخل - عامر عليان</title>
<style>
body {
    font-family: Arial, sans-serif;
    margin: 0;
    padding: 0;
    background-image: url('https://images.unsplash.com/photo-1521791136064-7986c2920216');
    background-size: cover;
    background-position: center;
    background-attachment: fixed;
    color: #fff;
}
header {
    background-color: rgba(0, 123, 255, 0.8);
    color: white;
    padding: 20px;
    text-align: center;
    font-size: 24px;
    font-weight: bold;
}
main {
    padding: 20px;
    background-color: rgba(0,0,0,0.5);
    max-width: 900px;
    margin: 30px auto;
    border-radius: 10px;
}
label { display: block; margin-top: 10px; }
input, select { padding: 5px; margin-top: 5px; width: 100%; }
button { margin-top: 15px; padding: 10px 15px; background-color: #007BFF; color: white; border: none; cursor: pointer; width: 100%; }
button:hover { background-color: #0056b3; }
#printBtn, #saveExcelBtn { display: block; width: 49%; margin-top: 10px; }
table { width: 100%; margin-top: 20px; border-collapse: collapse; color: black; background-color: white; }
th, td { border: 1px solid #000; padding: 8px; text-align: center; }
th { background-color: #007BFF; color: white; }
.action-btn { background-color: #ffc107; color: black; padding: 5px 10px; margin: 2px; cursor: pointer; border: none; }
.action-btn.delete { background-color: #dc3545; color: white; }
.action-btn:hover { opacity: 0.8; }
</style>
</head>
<body>

<header>عامر عليان</header>

<main>
<h1>حساب ضريبة الدخل</h1>

<label>طريقة الحساب:</label>
<select id="period">
<option value="monthly">شهري</option>
<option value="yearly">سنوي</option>
</select>

<label id="periodLabel">الشهر/السنة:</label>
<select id="monthYearSelect"></select>

<hr>

<label>الاسم:</label>
<input type="text" id="name" placeholder="أدخل الاسم">

<label>الراتب الأساسي (JD):</label>
<input type="number" id="salary" placeholder="أدخل الراتب" min="0">

<label>العمولة (JD):</label>
<input type="number" id="commission" placeholder="أدخل العمولة (اختياري)">

<label>الحالة الاجتماعية:</label>
<select id="status">
<option value="single">أعزب</option>
<option value="married">عائلي</option>
</select>

<button id="calculateBtn">احسب وأضف للجدول</button>
<div style="display:flex; justify-content:space-between;">
    <button id="printBtn" onclick="printTable()">طباعة الجدول</button>
    <button id="saveExcelBtn" onclick="saveTableToExcel()">حفظ الجدول Excel</button>
</div>

<table id="taxTable">
<thead>
<tr>
<th>الاسم</th>
<th>الراتب (JD)</th>
<th>العمولة (JD)</th>
<th>الدخل الإجمالي (JD)</th>
<th>الحالة الاجتماعية</th>
<th>طريقة الحساب</th>
<th>الفترة</th>
<th>الضريبة (JD)</th>
<th>خيارات</th>
</tr>
</thead>
<tbody>
</tbody>
</table>

</main>

<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script>
const monthNames = ["يناير","فبراير","مارس","أبريل","مايو","يونيو","يوليو","أغسطس","سبتمبر","أكتوبر","نوفمبر","ديسمبر"];
const currentYear = new Date().getFullYear();
const periodSelect = document.getElementById('period');
const monthYearSelect = document.getElementById('monthYearSelect');

function populateMonthYear() {
    monthYearSelect.innerHTML = '';
    if(periodSelect.value === 'monthly'){
        monthNames.forEach((month, index) => {
            const option = document.createElement('option');
            option.value = month;
            option.textContent = month;
            if(index === new Date().getMonth()) option.selected = true;
            monthYearSelect.appendChild(option);
        });
    } else {
        for(let year = currentYear; year >= currentYear-5; year--){
            const option = document.createElement('option');
            option.value = year;
            option.textContent = year;
            if(year === currentYear) option.selected = true;
            monthYearSelect.appendChild(option);
        }
    }
}

populateMonthYear();
periodSelect.addEventListener('change', populateMonthYear);

function calculateTax(totalIncome, status, period){
    let exemption, taxableIncome, tax;
    if(period === 'monthly'){
        exemption = status === 'single' ? 750 : 1500;
        taxableIncome = totalIncome - exemption;
        if (taxableIncome < 0) taxableIncome = 0;
        if (taxableIncome <= 416.67) tax = taxableIncome * 0.05;
        else if (taxableIncome <= 833.33) tax = 416.67*0.05 + (taxableIncome-416.67)*0.10;
        else if (taxableIncome <= 1250) tax = 416.67*0.05 + 416.66*0.10 + (taxableIncome-833.33)*0.15;
        else if (taxableIncome <= 1666.67) tax = 416.67*0.05 + 416.66*0.10 + 416.67*0.15 + (taxableIncome-1250)*0.20;
        else tax = 416.67*0.05 + 416.66*0.10 + 416.67*0.15 + 416.67*0.20 + (taxableIncome-1666.67)*0.25;
    } else {
        exemption = status === 'single' ? 9000 : 18000;
        taxableIncome = totalIncome - exemption;
        if (taxableIncome < 0) taxableIncome = 0;
        if (taxableIncome <= 5000) tax = taxableIncome * 0.05;
        else if (taxableIncome <= 10000) tax = 5000*0.05 + (taxableIncome-5000)*0.10;
        else if (taxableIncome <= 15000) tax = 5000*0.05 + 5000*0.10 + (taxableIncome-10000)*0.15;
        else if (taxableIncome <= 20000) tax = 5000*0.05 + 5000*0.10 + 5000*0.15 + (taxableIncome-15000)*0.20;
        else tax = 5000*0.05 + 5000*0.10 + 5000*0.15 + 5000*0.20 + (taxableIncome-20000)*0.25;
    }
    return tax;
}

function addRow(name, salary, commission, status, period, monthYear){
    const totalIncome = salary + commission;
    const tax = calculateTax(totalIncome, status, period);
    const tbody = document.getElementById('taxTable').querySelector('tbody');
    const newRow = tbody.insertRow();

    newRow.insertCell(0).textContent = name;
    newRow.insertCell(1).textContent = salary.toFixed(2);
    newRow.insertCell(2).textContent = commission.toFixed(2);
    newRow.insertCell(3).textContent = totalIncome.toFixed(2);
    newRow.insertCell(4).textContent = status === 'single' ? 'أعزب' : 'عائلي';
    newRow.insertCell(5).textContent = period === 'monthly' ? 'شهري' : 'سنوي';
    newRow.insertCell(6).textContent = monthYear;
    newRow.insertCell(7).textContent = tax.toFixed(2);

    const actionsCell = newRow.insertCell(8);

    const editBtn = document.createElement('button');
    editBtn.textContent = 'تعديل';
    editBtn.classList.add('action-btn');
    editBtn.onclick = function(){
        document.getElementById('name').value = newRow.cells[0].textContent;
        document.getElementById('salary').value = newRow.cells[1].textContent;
        document.getElementById('commission').value = newRow.cells[2].textContent;
        document.getElementById('status').value = (newRow.cells[4].textContent === "أعزب" ? "single" : "married");
        newRow.remove();
    };

    const deleteBtn = document.createElement('button');
    deleteBtn.textContent = 'حذف';
    deleteBtn.classList.add('action-btn', 'delete');
    deleteBtn.onclick = function(){
        newRow.remove();
    };

    actionsCell.appendChild(editBtn);
    actionsCell.appendChild(deleteBtn);
}

document.getElementById("calculateBtn").addEventListener("click", function() {
    const name = document.getElementById('name').value.trim();
    const salaryInput = document.getElementById('salary').value.trim();
    const commissionInput = document.getElementById('commission').value.trim();
    const status = document.getElementById('status').value;
    const period = periodSelect.value;
    const monthYear = monthYearSelect.value;

    if (!name || !salaryInput) {
        alert('يرجى إدخال الاسم والراتب الأساسي');
        return;
    }

    let salary = parseFloat(salaryInput);
    let commission = commissionInput ? parseFloat(commissionInput) : 0;

    if (isNaN(salary) || salary < 0 || isNaN(commission) || commission < 0) {
        alert('يرجى إدخال راتب وعمولة صالحة');
        return;
    }

    addRow(name, salary, commission, status, period, monthYear);

    document.getElementById('name').value = '';
    document.getElementById('salary').value = '';
    document.getElementById('commission').value = '';
});

function printTable() {
    const printContents = document.getElementById('taxTable').outerHTML;
    const originalContents = document.body.innerHTML;
    document.body.innerHTML = printContents;
    window.print();
    document.body.innerHTML = originalContents;
    populateMonthYear();
}

function saveTableToExcel(){
    const table = document.getElementById("taxTable");
    const wb = XLSX.utils.book_new();
    const ws_data = [];

    const headers = [];
    for(let i=0;i<table.rows[0].cells.length-1;i++){
        headers.push(table.rows[0].cells[i].textContent);
    }
    ws_data.push(headers);

    for(let i=1;i<table.rows.length;i++){
        const rowData = [];
        for(let j=0;j<table.rows[i].cells.length-1;j++){
            rowData.push(table.rows[i].cells[j].textContent);
        }
        ws_data.push(rowData);
    }

    const ws = XLSX.utils.aoa_to_sheet(ws_data);
    XLSX.utils.book_append_sheet(wb, ws, "Tax Table");
    XLSX.writeFile(wb, "tax_table.xlsx");
}
</script>

</body>
</html>
