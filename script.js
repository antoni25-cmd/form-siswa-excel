document.addEventListener('DOMContentLoaded', () => {
    const studentForm = document.getElementById('studentForm');
    const tableBody = document.getElementById('tableBody');
    const exportBtn = document.getElementById('exportBtn');
    
    // Array to store student data
    let students = [];
    let rowNumber = 1;

    // Handle form submission
    studentForm.addEventListener('submit', function(e) {
        e.preventDefault();
        
        // Get form values
        const formData = new FormData(this);
        const student = {
            no: rowNumber++,
            nis: formData.get('nis'),
            nisn: formData.get('nisn'),
            nkk: formData.get('nkk'),
            nik: formData.get('nik'),
            nama: formData.get('nama').toUpperCase(),
            jenis_kelamin: formData.get('jenis_kelamin'),
            tempat_lahir: formData.get('tempat_lahir').toUpperCase(),
            tanggal_lahir: formData.get('tanggal_lahir'),
            no_hp: formData.get('no_hp'),
            agama: formData.get('agama'),
            anak_ke: formData.get('anak_ke'),
            dari_bersaudara: formData.get('dari_bersaudara'),
            berat_badan: formData.get('berat_badan'),
            tinggi_badan: formData.get('tinggi_badan'),
            jarak_rumah: formData.get('jarak_rumah'),
            cita_cita: formData.get('cita_cita'),
            no_kip: formData.get('no_kip'),
            no_pkh: formData.get('no_pkh'),
        };

        // Format dates if needed (e.g., DD/MM/YYYY)
        if(student.tanggal_lahir) {
            const dateObj = new Date(student.tanggal_lahir);
            const day = String(dateObj.getDate()).padStart(2, '0');
            const month = String(dateObj.getMonth() + 1).padStart(2, '0');
            const year = dateObj.getFullYear();
            student.tanggal_lahir_formatted = `${day}/${month}/${year}`;
        } else {
            student.tanggal_lahir_formatted = '';
        }

        // Add to array
        students.push(student);
        
        // Update table
        updateTable();
        
        // Reset form but keep focus on NIS
        this.reset();
        document.getElementById('nis').focus();
    });

    // Function to render table
    function updateTable() {
        if (students.length === 0) {
            tableBody.innerHTML = `
                <tr id="emptyRow">
                    <td colspan="20" class="empty-state">Belum ada data siswa yang ditambahkan.</td>
                </tr>
            `;
            exportBtn.disabled = true;
            return;
        }

        exportBtn.disabled = false;
        tableBody.innerHTML = '';

        students.forEach((student, index) => {
            const tr = document.createElement('tr');
            
            tr.innerHTML = `
                <td>${student.no}</td>
                <td>${student.nis}</td>
                <td>${student.nisn}</td>
                <td>${student.nkk}</td>
                <td>${student.nik}</td>
                <td>${student.nama}</td>
                <td>${student.jenis_kelamin}</td>
                <td>${student.tempat_lahir}</td>
                <td>${student.tanggal_lahir_formatted}</td>
                <td>${student.no_hp}</td>
                <td>${student.agama}</td>
                <td>${student.anak_ke}</td>
                <td>${student.dari_bersaudara}</td>
                <td>${student.berat_badan}</td>
                <td>${student.tinggi_badan}</td>
                <td>${student.jarak_rumah}</td>
                <td>${student.cita_cita}</td>
                <td>${student.no_kip}</td>
                <td>${student.no_pkh}</td>
                <td>
                    <button class="btn btn-danger delete-btn" data-index="${index}">Hapus</button>
                </td>
            `;
            
            tableBody.appendChild(tr);
        });

        // Add event listeners for delete buttons
        document.querySelectorAll('.delete-btn').forEach(btn => {
            btn.addEventListener('click', function() {
                const index = this.getAttribute('data-index');
                students.splice(index, 1);
                
                // Re-calculate numbers
                rowNumber = 1;
                students.forEach(s => s.no = rowNumber++);
                
                updateTable();
            });
        });
    }

    // Handle export to Excel using SheetJS
    exportBtn.addEventListener('click', () => {
        if (students.length === 0) return;

        // Prepare data for export
        const exportData = students.map(s => ({
            "NO": s.no,
            "NIS": s.nis,
            "NISN": s.nisn,
            "NKK": s.nkk,
            "NIK": s.nik,
            "NAMA": s.nama,
            "JENIS KELAMIN": s.jenis_kelamin,
            "TEMPAT LAHIR": s.tempat_lahir,
            "TANGGAL LAHIR": s.tanggal_lahir_formatted,
            "NO HP SISWA": s.no_hp,
            "AGAMA": s.agama,
            "ANAK KE": s.anak_ke,
            "DARI BERSAUDARA": s.dari_bersaudara,
            "BERAT BADAN": s.berat_badan,
            "TINGGI BADAN": s.tinggi_badan,
            "JARAK RUMAH KE SEKOLAH": s.jarak_rumah,
            "CITA-CITA": s.cita_cita,
            "No KIP": s.no_kip,
            "NO PKH": s.no_pkh
        }));

        // Create workbook
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.json_to_sheet(exportData);

        // Adjust column widths (approximate)
        const wscols = [
            {wch: 5},  // NO
            {wch: 15}, // NIS
            {wch: 15}, // NISN
            {wch: 20}, // NKK
            {wch: 20}, // NIK
            {wch: 30}, // NAMA
            {wch: 15}, // JENIS KELAMIN
            {wch: 20}, // TEMPAT LAHIR
            {wch: 15}, // TANGGAL LAHIR
            {wch: 15}, // NO HP
            {wch: 15}, // AGAMA
            {wch: 10}, // ANAK KE
            {wch: 15}, // DARI BERSAUDARA
            {wch: 15}, // BERAT
            {wch: 15}, // TINGGI
            {wch: 25}, // JARAK RUMAH
            {wch: 20}, // CITA-CITA
            {wch: 20}, // KIP
            {wch: 20}  // PKH
        ];
        ws['!cols'] = wscols;

        XLSX.utils.book_append_sheet(wb, ws, "Data Siswa");
        
        // Generate filename with date
        const dateStr = new Date().toISOString().slice(0, 10);
        const fileName = `Data_Siswa_${dateStr}.xlsx`;

        // Save file
        XLSX.writeFile(wb, fileName);
    });
});
