/**
 * Om Sai Electric - Client Management System
 * Stores data in localStorage, supports Excel import/export
 */

const STORAGE_KEY = 'om_sai_electric_clients';
const EXCEL_HEADERS = ['BILL No', 'Contact', 'Client Name', 'Shop Name', 'Date', 'Service', 'Product', 'Price', 'Warranty', 'City', 'Address'];

// Get clients from localStorage
function getClients() {
    try {
        const data = localStorage.getItem(STORAGE_KEY);
        return data ? JSON.parse(data) : [];
    } catch (e) {
        return [];
    }
}

// Save clients to localStorage
function saveClients(clients) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(clients));
}

// Generate unique ID
function generateId() {
    return Date.now().toString(36) + Math.random().toString(36).substr(2);
}

// Show toast notification
function showToast(message) {
    const existing = document.querySelector('.toast');
    if (existing) existing.remove();

    const toast = document.createElement('div');
    toast.className = 'toast';
    toast.textContent = message;
    document.body.appendChild(toast);

    setTimeout(() => toast.remove(), 3000);
}

// Render table
function renderTable(clients = null) {
    const data = clients !== null ? clients : getClients();
    const tbody = document.getElementById('tableBody');
    const recordCount = document.getElementById('recordCount');

    tbody.innerHTML = '';

    if (data.length === 0) {
        tbody.innerHTML = '<tr><td colspan="12" style="text-align:center;padding:2rem;color:#6c757d;">No client records yet. Add one above or import from Excel.</td></tr>';
    } else {
        data.forEach(client => {
            const contact = client.contact || client.phoneNo || '';
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${escapeHtml(client.billNo)}</td>
                <td>${escapeHtml(contact)}</td>
                <td>${escapeHtml(client.clientName)}</td>
                <td>${escapeHtml(client.shopName)}</td>
                <td>${escapeHtml(client.dateOfBuying)}</td>
                <td>${escapeHtml(client.service)}</td>
                <td>${escapeHtml(client.product)}</td>
                <td>${escapeHtml(client.price)}</td>
                <td>${escapeHtml(client.warranty)}</td>
                <td>${escapeHtml(client.city)}</td>
                <td>${escapeHtml(client.address)}</td>
                <td class="actions-cell">
                    <button type="button" class="btn btn-edit" data-id="${client.id}">Edit</button>
                    <button type="button" class="btn btn-danger" data-id="${client.id}">Delete</button>
                </td>
            `;
            tbody.appendChild(tr);
        });
    }

    recordCount.textContent = `${data.length} record${data.length !== 1 ? 's' : ''}`;
}

function escapeHtml(text) {
    if (text == null || text === '') return '';
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
}

// Add client
function addClient(client) {
    const clients = getClients();
    client.id = generateId();
    clients.push(client);
    saveClients(clients);
    renderTable();
    showToast('Client saved successfully!');
}

// Update client
function updateClient(id, updated) {
    const clients = getClients();
    const index = clients.findIndex(c => c.id === id);
    if (index === -1) return;
    clients[index] = { ...clients[index], ...updated };
    saveClients(clients);
    renderTable();
    showToast('Client updated successfully!');
}

// Delete client
function deleteClient(id) {
    if (!confirm('Are you sure you want to delete this client?')) return;
    const clients = getClients().filter(c => c.id !== id);
    saveClients(clients);
    renderTable();
    showToast('Client deleted.');
}

// Get form data
function getFormData(formId) {
    const form = document.getElementById(formId);
    const isEdit = formId === 'editForm';
    const id = (name) => (isEdit ? 'edit' + name.charAt(0).toUpperCase() + name.slice(1) : name);
    return {
        billNo: (form.querySelector('#' + id('billNo'))?.value || '').trim(),
        contact: (form.querySelector('#' + id('contact'))?.value || '').trim(),
        clientName: (form.querySelector('#' + id('clientName'))?.value || '').trim(),
        shopName: (form.querySelector('#' + id('shopName'))?.value || '').trim() || 'Om Sai Electric',
        dateOfBuying: form.querySelector('#' + id('dateOfBuying'))?.value || '',
        service: (form.querySelector('#' + id('service'))?.value || '').trim(),
        product: (form.querySelector('#' + id('product'))?.value || '').trim(),
        price: (form.querySelector('#' + id('price'))?.value || '').trim(),
        warranty: (form.querySelector('#' + id('warranty'))?.value || '').trim(),
        city: (form.querySelector('#' + id('city'))?.value || '').trim(),
        address: (form.querySelector('#' + id('address'))?.value || '').trim()
    };
}

// Export to Excel
function exportToExcel() {
    const clients = getClients();
    if (clients.length === 0) {
        showToast('No data to export.');
        return;
    }

    const rows = [
        EXCEL_HEADERS,
        ...clients.map(c => [
            c.billNo,
            c.contact || c.phoneNo || '',
            c.clientName,
            c.shopName,
            c.dateOfBuying,
            c.service || '',
            c.product,
            c.price || '',
            c.warranty,
            c.city,
            c.address
        ])
    ];

    const ws = XLSX.utils.aoa_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Om Sai Electric Clients');

    const fileName = `Om_Sai_Electric_Clients_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, fileName);
    showToast('Exported to Excel successfully!');
}

// Import from Excel
function importFromExcel(file) {
    const reader = new FileReader();
    reader.onload = function (e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheetName = workbook.SheetNames[0];
            const sheet = workbook.Sheets[sheetName];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

            if (rows.length < 2) {
                showToast('Excel file has no data rows.');
                return;
            }

            const headers = rows[0].map(h => String(h || '').trim());
            const clients = getClients();
            let addedCount = 0;

            for (let i = 1; i < rows.length; i++) {
                const row = rows[i];
                if (!row || row.every(cell => cell === undefined || cell === null || String(cell).trim() === '')) continue;

                const client = {
                    id: generateId(),
                    billNo: String(row[headers.indexOf('BILL No')] ?? row[headers.indexOf('Bill No')] ?? row[0] ?? '').trim(),
                    contact: String(row[headers.indexOf('Contact')] ?? row[headers.indexOf('Phone No')] ?? row[1] ?? '').trim(),
                    clientName: String(row[headers.indexOf('Client Name')] ?? row[2] ?? '').trim(),
                    shopName: String(row[headers.indexOf('Shop Name')] ?? row[3] ?? 'Om Sai Electric').trim() || 'Om Sai Electric',
                    dateOfBuying: formatDate(row[headers.indexOf('Date')] ?? row[headers.indexOf('Date of Buying')] ?? row[4]),
                    service: String(row[headers.indexOf('Service')] ?? row[5] ?? '').trim(),
                    product: String(row[headers.indexOf('Product')] ?? row[6] ?? '').trim(),
                    price: String(row[headers.indexOf('Price')] ?? row[7] ?? '').trim(),
                    warranty: String(row[headers.indexOf('Warranty')] ?? row[8] ?? '').trim(),
                    city: String(row[headers.indexOf('City')] ?? row[9] ?? '').trim(),
                    address: String(row[headers.indexOf('Address')] ?? row[10] ?? '').trim()
                };

                if (client.billNo || client.clientName || client.contact) {
                    clients.push(client);
                    addedCount++;
                }
            }

            saveClients(clients);
            renderTable();
            showToast(`Imported ${addedCount} new record(s). Total: ${clients.length} records.`);
        } catch (err) {
            showToast('Error reading Excel file. Please check the format.');
            console.error(err);
        }
    };
    reader.readAsArrayBuffer(file);
}

function formatDate(val) {
    if (!val) return '';
    if (val instanceof Date) return val.toISOString().slice(0, 10);
    const str = String(val);
    if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
    const d = new Date(val);
    return isNaN(d.getTime()) ? str : d.toISOString().slice(0, 10);
}

// Search
function filterClients(query) {
    const clients = getClients();
    const q = query.toLowerCase().trim();
    if (!q) return clients;
    return clients.filter(c =>
        (c.billNo && c.billNo.toLowerCase().includes(q)) ||
        ((c.contact || c.phoneNo) && String(c.contact || c.phoneNo).includes(q)) ||
        (c.clientName && c.clientName.toLowerCase().includes(q)) ||
        (c.shopName && c.shopName.toLowerCase().includes(q)) ||
        (c.service && c.service.toLowerCase().includes(q)) ||
        (c.product && c.product.toLowerCase().includes(q)) ||
        (c.price && String(c.price).includes(q)) ||
        (c.city && c.city.toLowerCase().includes(q)) ||
        (c.address && c.address.toLowerCase().includes(q))
    );
}

// Open edit modal
function openEditModal(client) {
    document.getElementById('editId').value = client.id;
    document.getElementById('editBillNo').value = client.billNo;
    document.getElementById('editContact').value = client.contact || client.phoneNo || '';
    document.getElementById('editClientName').value = client.clientName;
    document.getElementById('editShopName').value = client.shopName;
    document.getElementById('editDateOfBuying').value = client.dateOfBuying;
    document.getElementById('editService').value = client.service || '';
    document.getElementById('editProduct').value = client.product;
    document.getElementById('editPrice').value = client.price || '';
    document.getElementById('editWarranty').value = client.warranty || '';
    document.getElementById('editCity').value = client.city || '';
    document.getElementById('editAddress').value = client.address || '';
    document.getElementById('editModal').classList.add('active');
}

// Close edit modal
function closeEditModal() {
    document.getElementById('editModal').classList.remove('active');
}

// Initialize
document.addEventListener('DOMContentLoaded', () => {
    // Set default date to today
    document.getElementById('dateOfBuying').valueAsDate = new Date();

    // Form submit
    document.getElementById('clientForm').addEventListener('submit', (e) => {
        e.preventDefault();
        const data = getFormData('clientForm');
        addClient(data);
        e.target.reset();
        document.getElementById('dateOfBuying').valueAsDate = new Date();
    });

    // Excel export
    document.getElementById('excelExport').addEventListener('click', exportToExcel);

    // Excel import
    document.getElementById('excelImport').addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (file) {
            importFromExcel(file);
            e.target.value = '';
        }
    });

    // Search
    document.getElementById('searchInput').addEventListener('input', (e) => {
        const filtered = filterClients(e.target.value);
        renderTable(filtered);
    });

    // Table actions (Edit/Delete) - event delegation
    document.getElementById('clientTable').addEventListener('click', (e) => {
        const btn = e.target.closest('button[data-id]');
        if (!btn) return;
        const id = btn.dataset.id;
        const client = getClients().find(c => c.id === id);
        if (!client) return;

        if (btn.classList.contains('btn-edit')) {
            openEditModal(client);
        } else if (btn.classList.contains('btn-danger')) {
            deleteClient(id);
        }
    });

    // Edit form submit
    document.getElementById('editForm').addEventListener('submit', (e) => {
        e.preventDefault();
        const id = document.getElementById('editId').value;
        const data = getFormData('editForm');
        updateClient(id, data);
        closeEditModal();
    });

    // Modal close
    document.getElementById('modalClose').addEventListener('click', closeEditModal);
    document.getElementById('cancelEdit').addEventListener('click', closeEditModal);
    document.getElementById('editModal').addEventListener('click', (e) => {
        if (e.target.id === 'editModal') closeEditModal();
    });

    // Initial render
    renderTable();
});
