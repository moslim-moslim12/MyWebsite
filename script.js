document.getElementById('excelFile').addEventListener('change', readExcel);

function readExcel(event) {

    const file = event.target.files[0];

    if (!file) {
        return;
    }

    const reader = new FileReader();

    reader.onload = function(e) {

        const data = new Uint8Array(e.target.result);

        // Read workbook
        const workbook = XLSX.read(data, { type: 'array' });

        // First sheet
        const sheetName = workbook.SheetNames[0];

        const worksheet = workbook.Sheets[sheetName];

        // Convert Excel to JSON
        const excelData = XLSX.utils.sheet_to_json(worksheet);

        console.log(excelData);

        const tableBody = document.getElementById('tableBody');

        tableBody.innerHTML = '';

        excelData.forEach(row => {

            const tr = document.createElement('tr');

            // IMPORTANT:
            // Column names must EXACTLY match your Excel file

            tr.innerHTML = `
                <td>${row["First Name"] || ''}</td>
                <td>${row["Last Name"] || ''}</td>
                <td>${row["ID"] || ''}</td>
                <td>${row["Birthday"] || ''}</td>
                <td>
                    <button class="btn btn-danger btn-sm delete-btn">
                        Supprimer
                    </button>
                </td>
            `;

            tableBody.appendChild(tr);

            // Delete row
            tr.querySelector('.delete-btn').addEventListener('click', () => {
                tr.remove();
            });
        });
    };

    reader.readAsArrayBuffer(file);
}