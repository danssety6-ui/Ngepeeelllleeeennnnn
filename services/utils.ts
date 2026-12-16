
// Type declarations for window-loaded libraries
declare var XLSX: any;
declare var jspdf: any;

export function roundBasedOnRule(value: number): number {
    if (!value || value === 0) return 0;
    const remainder = value % 1000;
    if (remainder > 400) {
        return Math.ceil(value / 1000) * 1000;
    }
    return Math.floor(value / 1000) * 1000;
}

export function getBankAdminFee(month: string, year: string): number {
    const parsedYear = parseInt(year, 10);
    if (parsedYear > 2026 || (parsedYear === 2026 && month === 'Desember')) {
        return 4500;
    }
    return 3000;
}

export function calculateAndFormatTotal(billValue: number | string): string {
    const bill = parseInt(String(billValue)) || 0;
    if (bill === 0) return '0';

    const totalWithAdmin = bill + 2000;
    const roundedTotal = roundBasedOnRule(totalWithAdmin);
    
    return roundedTotal.toLocaleString('id-ID');
}

export function exportToExcel(data: any[], month: string, year: string) {
    let totalsRow = {};
    // Only add totals if it's a report, not a template
    if (month !== 'Template') {
        const totalPokokRaw = data.reduce((sum, row) => sum + (row['Tagihan Pokok (Rp)'] || 0), 0);
        const totalKeseluruhan = data.reduce((sum, row) => sum + (row['Total (Rp)'] || 0), 0);
        const roundedTotalPokok = roundBasedOnRule(totalPokokRaw);
        
        data.push({}); // Spacer row
        totalsRow = {
            'Nama Pelanggan': 'TOTAL KESELURUHAN',
            'Tagihan Pokok (Rp)': `${roundedTotalPokok} (Asli: ${totalPokokRaw})`,
            'Total (Rp)': totalKeseluruhan,
        };
        data.push(totalsRow);
    }
    
    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Laporan');
    const fileName = month === 'Template' ? 'Template_Tagihan.xlsx' : `Laporan Tagihan - ${month} ${year}.xlsx`;
    XLSX.writeFile(workbook, fileName);
}

export function exportToPdf(data: any[], month: string, year: string) {
    const { jsPDF } = jspdf;
    const doc = new jsPDF();
    
    const totalPokokRaw = data.reduce((sum, row) => sum + row['Tagihan Pokok (Rp)'], 0);
    const totalKeseluruhan = data.reduce((sum, row) => sum + row['Total (Rp)'], 0);
    const roundedTotalPokok = roundBasedOnRule(totalPokokRaw);

    doc.text(`Laporan Tagihan Listrik - ${month} ${year}`, 14, 15);
    (doc as any).autoTable({
        head: [['No', 'ID', 'Nama', 'Tagihan', 'Total', 'Status', 'Catatan']],
        body: data.map(row => Object.values(row)),
        foot: [
            ['', '', 'TOTAL (DIBULATKAN)', roundedTotalPokok.toLocaleString('id-ID'), totalKeseluruhan.toLocaleString('id-ID'), '', ''],
            ['', '', 'TOTAL (ASLI)', totalPokokRaw.toLocaleString('id-ID'), '', '', '']
        ],
        footStyles: {
            fontStyle: 'bold',
            fillColor: [230, 230, 230],
            textColor: [0,0,0]
        },
        startY: 20,
        theme: 'grid',
        styles: { fontSize: 8 },
        headStyles: { fillColor: [22, 160, 133] }
    });

    doc.save(`Laporan Tagihan - ${month} ${year}.pdf`);
}
