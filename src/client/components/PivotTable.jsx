import React, { useState, useEffect } from 'react';
import LicenseReportService from '../services/LicenseReportService';
import './PivotTable.css';

/**
 * Pivot Table Component that replicates the exact Combined Report structure with sub-columns
 * Shows Customer Names as columns with 4 sub-columns each, License SKUs + PR Contracts as rows
 */
const PivotTable = () => {
    const [data, setData] = useState(null);
    const [loading, setLoading] = useState(true);
    const [error, setError] = useState(null);

    useEffect(() => {
        loadData();
    }, []);

    const loadData = async () => {
        try {
            setLoading(true);
            setError(null);
            
            const licenseService = new LicenseReportService();
            const pivotData = await licenseService.fetchLicenseData();
            
            setData(pivotData);
        } catch (err) {
            console.error('Error loading pivot data:', err);
            setError(err.message || 'Failed to load data');
        } finally {
            setLoading(false);
        }
    };

    const formatNumber = (value, isPrice = false) => {
        if (value === 0) return '';
        if (isPrice) {
            return value.toLocaleString(undefined, { 
                minimumFractionDigits: 2,
                maximumFractionDigits: 2 
            });
        }
        return value.toLocaleString(undefined, { 
            minimumFractionDigits: 0,
            maximumFractionDigits: 2 
        });
    };

    const exportToExcel = async () => {
        if (!data || !data.pivotTable) {
            alert('No data available to export');
            return;
        }

        try {
            const XLSX = await import('xlsx');
            const subColumns = [
                { key: 'allocatedUnits', label: 'Allocated Units' },
                { key: 'totalCost', label: 'Total Cost' },
                { key: 'costPriceUnit', label: 'Cost Price/Unit' },
                { key: 'sellingPriceUnit', label: 'Selling Price/Unit' }
            ];

            const excelData = [];
            const headerRow1 = ['License SKU', 'PR Contract'];
            data.customers.forEach(customer => {
                headerRow1.push(customer, '', '', '');
            });
            headerRow1.push('Total', '', '', '');
            excelData.push(headerRow1);

            const headerRow2 = ['', ''];
            data.customers.forEach(() => {
                subColumns.forEach(subCol => {
                    headerRow2.push(subCol.label);
                });
            });
            subColumns.forEach(subCol => {
                headerRow2.push(subCol.label);
            });
            excelData.push(headerRow2);

            data.pivotTable.forEach(row => {
                const dataRow = [row.license, row.prContract];
                data.customers.forEach(customer => {
                    const customerData = row.data[customer] || {};
                    subColumns.forEach(subCol => {
                        const value = customerData[subCol.key] || 0;
                        dataRow.push(value === 0 ? '' : value);
                    });
                });
                subColumns.forEach(subCol => {
                    const value = row.rowTotals[subCol.key] || 0;
                    dataRow.push(value === 0 ? '' : value);
                });
                excelData.push(dataRow);
            });

            const totalRow = ['Total', ''];
            data.customers.forEach(customer => {
                const customerTotals = data.columnTotals[customer] || {};
                subColumns.forEach(subCol => {
                    const value = customerTotals[subCol.key] || 0;
                    totalRow.push(value === 0 ? '' : value);
                });
            });
            subColumns.forEach(subCol => {
                const value = data.grandTotals[subCol.key] || 0;
                totalRow.push(value === 0 ? '' : value);
            });
            excelData.push(totalRow);

            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.aoa_to_sheet(excelData);
            const colWidths = [{ wch: 50 }, { wch: 20 }];
            data.customers.forEach(() => {
                colWidths.push({ wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 15 });
            });
            colWidths.push({ wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 15 });
            ws['!cols'] = colWidths;

            const merges = [];
            let colIndex = 2;
            data.customers.forEach(() => {
                merges.push({
                    s: { r: 0, c: colIndex },
                    e: { r: 0, c: colIndex + 3 }
                });
                colIndex += 4;
            });
            merges.push({
                s: { r: 0, c: colIndex },
                e: { r: 0, c: colIndex + 3 }
            });
            ws['!merges'] = merges;

            XLSX.utils.book_append_sheet(wb, ws, 'Combined Report');
            const today = new Date();
            const dateStr = today.toISOString().split('T')[0];
            const filename = `Combined_Report_${dateStr}.xlsx`;
            XLSX.writeFile(wb, filename);
            alert('Excel file downloaded successfully!');

        } catch (error) {
            console.error('Error exporting to Excel:', error);
            alert('Failed to export to Excel. Please try again.');
        }
    };

    const exportToPDF = async () => {
        if (!data || !data.pivotTable) {
            alert('No data available to export');
            return;
        }

        try {
            console.log('Starting enhanced PDF export with equal column widths...');

            const today = new Date();
            const dateStr = today.toLocaleDateString();

            // Sub-column definitions
            const subColumns = [
                { key: 'allocatedUnits', label: 'Allocated Units' },
                { key: 'totalCost', label: 'Total Cost' },
                { key: 'costPriceUnit', label: 'Cost Price/Unit' },
                { key: 'sellingPriceUnit', label: 'Selling Price/Unit' }
            ];

            // Increased to 3 customers per page for better space utilization
            const customersPerPage = 3;
            const customerGroups = [];
            for (let i = 0; i < data.customers.length; i += customersPerPage) {
                customerGroups.push(data.customers.slice(i, i + customersPerPage));
            }

            // Generate HTML for all pages
            let allPagesHTML = '';

            customerGroups.forEach((customerGroup, pageIndex) => {
                const isLastPage = pageIndex === customerGroups.length - 1;
                
                let pageHTML = `
                    <div class="page" ${isLastPage ? '' : 'style="page-break-after: always;"'}>
                        <div class="header">
                            <h1>Combined Report - Page ${pageIndex + 1} of ${customerGroups.length}</h1>
                            <p>License Allocation Report with PR Contracts</p>
                            <p>Generated on: ${dateStr}</p>
                            <p>Customers: ${customerGroup.join(', ')}</p>
                        </div>
                        
                        <table class="pivot-table">
                            <thead>
                                <tr>
                                    <th class="license-sku-header" rowspan="2">License SKU</th>
                                    <th class="pr-contract-header" rowspan="2">PR Contract</th>
                `;

                customerGroup.forEach(customer => {
                    pageHTML += `<th class="customer-header" colspan="4">${customer}</th>`;
                });
                
                pageHTML += `
                                </tr>
                                <tr>
                `;

                customerGroup.forEach(() => {
                    subColumns.forEach(subCol => {
                        pageHTML += `<th class="sub-column-header">${subCol.label}</th>`;
                    });
                });
                
                pageHTML += `
                                </tr>
                            </thead>
                            <tbody>
                `;

                data.pivotTable.forEach(row => {
                    pageHTML += `
                        <tr class="data-row">
                            <td class="license-sku-cell">${row.license}</td>
                            <td class="pr-contract-cell">${row.prContract}</td>
                    `;

                    customerGroup.forEach(customer => {
                        const customerData = row.data[customer] || {};
                        subColumns.forEach(subCol => {
                            const value = customerData[subCol.key] || 0;
                            const formattedValue = value === 0 ? '' : (subCol.key.includes('price') || subCol.key === 'totalCost' ? 
                                value.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }) :
                                value.toLocaleString(undefined, { minimumFractionDigits: 0, maximumFractionDigits: 2 }));
                            pageHTML += `<td class="data-cell">${formattedValue}</td>`;
                        });
                    });

                    pageHTML += `</tr>`;
                });

                pageHTML += `
                            <tr class="totals-row">
                                <td class="total-label"><strong>Total</strong></td>
                                <td class="pr-contract-total"></td>
                `;

                customerGroup.forEach(customer => {
                    const customerTotals = data.columnTotals[customer] || {};
                    subColumns.forEach(subCol => {
                        const value = customerTotals[subCol.key] || 0;
                        const formattedValue = value === 0 ? '' : (subCol.key.includes('price') || subCol.key === 'totalCost' ? 
                            value.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }) :
                            value.toLocaleString(undefined, { miniminFractionDigits: 0, maximumFractionDigits: 2 }));
                        pageHTML += `<td class="column-total"><strong>${formattedValue}</strong></td>`;
                    });
                });

                pageHTML += `
                            </tr>
                            </tbody>
                        </table>
                        
                        <!-- Add Data Source Note to last page -->
                        ${isLastPage ? `
                        <div class="data-source-note">
                            <h3>📋 Data Source Information</h3>
                            <p><strong>Source Table:</strong> x_hete_hex_sn_lice_customer_licenses_track</p>
                            <p><strong>Filter Conditions:</strong></p>
                            <ul>
                                <li>✓ License field must not be empty</li>
                                <li>✓ Customer must be active</li>
                                <li>✓ Excludes sample/test data</li>
                            </ul>
                            <p><strong>Raw Filter:</strong> <code>licenseISNOTEMPTY^customer.active=true^licenseNOT LIKEsample</code></p>
                        </div>
                        ` : ''}
                    </div>
                `;

                allPagesHTML += pageHTML;
            });

            // Create complete printable HTML with EQUAL COLUMN WIDTHS
            const printHTML = `
                <!DOCTYPE html>
                <html>
                <head>
                    <title>Combined Report - ${dateStr}</title>
                    <meta charset="utf-8">
                    <style>
                        * {
                            box-sizing: border-box;
                        }
                        body { 
                            font-family: Arial, sans-serif; 
                            margin: 0;
                            padding: 20px;
                            background: white;
                            font-size: 12px;
                        }
                        .page {
                            width: 100%;
                            min-height: 100vh;
                            padding: 20px 0;
                        }
                        .header { 
                            text-align: center; 
                            margin-bottom: 20px; 
                            border-bottom: 2px solid #333;
                            padding-bottom: 10px;
                        }
                        .header h1 { 
                            margin: 0; 
                            color: #333; 
                            font-size: 18px;
                        }
                        .header p { 
                            margin: 5px 0; 
                            color: #666; 
                            font-size: 11px;
                        }
                        .pivot-table {
                            width: 100%;
                            border-collapse: collapse;
                            font-size: 8px;
                            background-color: #ffffff;
                            margin-bottom: 20px;
                            table-layout: fixed; /* FIXED LAYOUT FOR EQUAL WIDTHS */
                        }
                        .pivot-table th, .pivot-table td {
                            border: 1px solid #dee2e6;
                            padding: 2px 3px;
                            text-align: center;
                            word-wrap: break-word;
                            vertical-align: middle;
                            overflow: hidden;
                        }
                        
                        /* EQUAL WIDTH DISTRIBUTION */
                        .license-sku-header, .license-sku-cell {
                            text-align: left !important;
                            font-weight: 500;
                            background-color: #f8f9fa;
                            width: 30%; /* Fixed 30% for License SKU */
                            font-size: 7px;
                            line-height: 1.2;
                        }
                        .pr-contract-header, .pr-contract-cell {
                            text-align: center !important;
                            font-weight: 500;
                            background-color: #e3f2fd;
                            width: 15%; /* Fixed 15% for PR Contract */
                            font-size: 7px;
                        }
                        
                        /* CUSTOMER HEADERS - Equal distribution of remaining 55% */
                        .customer-header {
                            background-color: #d1ecf1 !important;
                            color: #0c5460 !important;
                            font-weight: 700;
                            font-size: 8px;
                            width: 18.33%; /* 55% ÷ 3 customers = 18.33% each */
                        }
                        
                        /* SUB-COLUMNS - Each customer's 18.33% divided by 4 sub-columns = 4.58% each */
                        .sub-column-header {
                            background-color: #f8f9fa !important;
                            font-weight: 600;
                            color: #495057;
                            font-size: 6px;
                            width: 4.58%; /* 18.33% ÷ 4 = 4.58% each sub-column */
                        }
                        
                        /* DATA CELLS - Same width as sub-column headers */
                        .data-cell {
                            text-align: right !important;
                            font-family: 'Courier New', monospace;
                            font-size: 6px;
                            width: 4.58%; /* Same as sub-column header */
                        }
                        
                        .column-total {
                            text-align: right !important;
                            font-weight: 700;
                            color: #155724;
                            background-color: #d4edda !important;
                            font-size: 6px;
                            width: 4.58%; /* Same as sub-column header */
                        }
                        
                        .total-label {
                            background-color: #c3e6cb !important;
                            font-weight: 700;
                            color: #155724;
                            text-align: left !important;
                            font-size: 7px;
                            width: 30%; /* Same as License SKU */
                        }
                        .pr-contract-total {
                            background-color: #c3e6cb !important;
                            width: 15%; /* Same as PR Contract */
                        }
                        .totals-row {
                            background-color: #d4edda;
                        }
                        
                        /* Data Source Note Styling */
                        .data-source-note {
                            background-color: #f8f9fa;
                            border: 1px solid #dee2e6;
                            border-radius: 5px;
                            padding: 15px;
                            margin-top: 20px;
                            font-size: 10px;
                        }
                        .data-source-note h3 {
                            margin: 0 0 10px 0;
                            color: #495057;
                            font-size: 12px;
                        }
                        .data-source-note p {
                            margin: 5px 0;
                            color: #6c757d;
                        }
                        .data-source-note ul {
                            margin: 5px 0;
                            padding-left: 20px;
                        }
                        .data-source-note li {
                            margin: 2px 0;
                            color: #6c757d;
                        }
                        .data-source-note code {
                            background-color: #e9ecef;
                            padding: 2px 4px;
                            border-radius: 3px;
                            font-family: 'Courier New', monospace;
                            font-size: 9px;
                        }
                        
                        /* Print button and instructions */
                        .print-instructions {
                            position: fixed;
                            top: 10px;
                            right: 10px;
                            background: #007bff;
                            color: white;
                            padding: 15px;
                            border-radius: 5px;
                            font-size: 14px;
                            z-index: 1000;
                            max-width: 350px;
                        }
                        .print-button {
                            background: #28a745;
                            color: white;
                            border: none;
                            padding: 10px 20px;
                            border-radius: 5px;
                            cursor: pointer;
                            font-size: 14px;
                            margin-top: 10px;
                            width: 100%;
                        }
                        .print-button:hover {
                            background: #218838;
                        }
                        
                        @page {
                            size: A4 landscape;
                            margin: 0.4in;
                        }
                        @media print {
                            .print-instructions {
                                display: none !important;
                            }
                            body { 
                                padding: 0;
                                font-size: 7px;
                            }
                            .page {
                                padding: 5px 0;
                            }
                            .pivot-table { 
                                font-size: 6px;
                            }
                            .pivot-table th, .pivot-table td {
                                padding: 1px 2px;
                            }
                            .data-source-note {
                                font-size: 8px;
                            }
                            .data-source-note h3 {
                                font-size: 10px;
                            }
                            .data-source-note code {
                                font-size: 7px;
                            }
                            /* Maintain proportions in print */
                            .license-sku-header, .license-sku-cell, .total-label {
                                width: 30% !important;
                            }
                            .pr-contract-header, .pr-contract-cell, .pr-contract-total {
                                width: 15% !important;
                            }
                            .customer-header {
                                width: 18.33% !important;
                            }
                            .sub-column-header, .data-cell, .column-total {
                                width: 4.58% !important;
                            }
                        }
                    </style>
                </head>
                <body>
                    <div class="print-instructions">
                        <strong>📄 PDF Export Ready!</strong><br>
                        <strong>✅ ${customersPerPage} customers per page</strong><br>
                        <strong>✅ Equal column widths</strong><br>
                        <strong>✅ Data source info included</strong><br>
                        Click to print/save as PDF:<br>
                        <button class="print-button" onclick="window.print()">🖨️ Print / Save as PDF</button>
                        <br><br>
                        <small>
                        💡 <strong>Tips:</strong><br>
                        • Choose "Save as PDF" in print dialog<br>
                        • Select "Landscape" orientation<br>
                        • Check "Background graphics"<br>
                        • Use "More settings" for custom options
                        </small>
                    </div>
                    
                    ${allPagesHTML}
                    
                    <script>
                        let printAttempted = false;
                        
                        function attemptPrint() {
                            if (!printAttempted) {
                                printAttempted = true;
                                console.log('Attempting to open print dialog...');
                                
                                try {
                                    window.print();
                                } catch (e) {
                                    console.error('Print failed:', e);
                                    alert('Please use Ctrl+P (Windows) or Cmd+P (Mac) to print this document.');
                                }
                            }
                        }
                        
                        window.addEventListener('load', function() {
                            console.log('Document loaded, ready for printing');
                        });
                        
                        document.addEventListener('keydown', function(e) {
                            if ((e.ctrlKey || e.metaKey) && e.key === 'p') {
                                e.preventDefault();
                                attemptPrint();
                            }
                        });
                    </script>
                </body>
                </html>
            `;

            // Create and open the print window
            const printWindow = window.open('', '_blank', 'width=1400,height=900,scrollbars=yes,resizable=yes');
            
            if (!printWindow) {
                alert('❌ Pop-up blocked! Please allow pop-ups for PDF export.\n\n📝 Alternative: Copy the table data and paste into a document editor.');
                return;
            }

            printWindow.document.write(printHTML);
            printWindow.document.close();

            // Success message with updated info
            console.log('PDF export window opened successfully with data source information');
            alert(`✅ PDF export ready with data source info!\n\n📄 A new window opened with your report.\n🖨️ Click the "Print / Save as PDF" button in the new window.\n📊 ${customerGroups.length} pages with ${customersPerPage} customers per page.\n📋 Filter conditions included at the bottom.`);

        } catch (error) {
            console.error('Error exporting to PDF:', error);
            alert(`❌ PDF export failed: ${error.message}\n\n📝 Try using your browser's print function (Ctrl+P) directly on this page.`);
        }
    };

    if (loading) {
        return (
            <div className="pivot-container">
                <div className="loading-state">
                    <div className="loading-spinner"></div>
                    <p>Loading Combined Report data...</p>
                </div>
            </div>
        );
    }

    if (error) {
        return (
            <div className="pivot-container">
                <div className="error-state">
                    <h3>Error Loading Report</h3>
                    <p>{error}</p>
                    <button onClick={loadData} className="retry-button">
                        Retry
                    </button>
                </div>
            </div>
        );
    }

    if (!data || !data.pivotTable || data.pivotTable.length === 0) {
        return (
            <div className="pivot-container">
                <div className="no-data-state">
                    <h3>No Data Available</h3>
                    <p>No license allocation data found matching the report criteria.</p>
                    <button onClick={loadData} className="retry-button">
                        Refresh
                    </button>
                </div>
            </div>
        );
    }

    const subColumns = [
        { key: 'allocatedUnits', label: 'Allocated Units', isPrice: false },
        { key: 'totalCost', label: 'Total Cost', isPrice: true },
        { key: 'costPriceUnit', label: 'Cost Price/Unit', isPrice: true },
        { key: 'sellingPriceUnit', label: 'Selling Price/Unit', isPrice: true }
    ];

    return (
        <div className="pivot-container">
            {/* Report Header with Export Buttons */}
            <div style={{ 
                display: 'flex', 
                justifyContent: 'space-between', 
                alignItems: 'center', 
                backgroundColor: 'white', 
                padding: '20px', 
                border: '1px solid #ccc', 
                borderRadius: '5px',
                marginBottom: '20px'
            }}>
                <h1 style={{ margin: '0', color: '#333' }}>Combined Report</h1>
                <div style={{ display: 'flex', gap: '10px' }}>
                    <button 
                        onClick={exportToExcel} 
                        style={{
                            backgroundColor: '#28a745',
                            color: 'white',
                            border: 'none',
                            padding: '12px 20px',
                            borderRadius: '5px',
                            cursor: 'pointer',
                            fontSize: '14px',
                            fontWeight: '600'
                        }}
                    >
                        📊 Export to Excel
                    </button>
                    <button 
                        onClick={exportToPDF} 
                        style={{
                            backgroundColor: '#dc3545',
                            color: 'white',
                            border: 'none',
                            padding: '12px 20px',
                            borderRadius: '5px',
                            cursor: 'pointer',
                            fontSize: '14px',
                            fontWeight: '600'
                        }}
                    >
                        📄 Export to PDF
                    </button>
                </div>
            </div>

            {/* Pivot Table - FIXED STRUCTURE */}
            <div className="pivot-table-wrapper">
                <table className="pivot-table">
                    <thead>
                        {/* First header row - Customer headers */}
                        <tr>
                            {/* License SKU header - spans 2 rows */}
                            <th className="license-sku-header" rowSpan="2">License SKU</th>
                            {/* PR Contract header - spans 2 rows, IMMEDIATELY after License SKU */}
                            <th className="pr-contract-header" rowSpan="2">PR Contract</th>
                            {/* Customer headers - each spans 4 columns */}
                            {data.customers.map((customer, index) => (
                                <th key={`customer-${index}`} className="customer-header" colSpan="4">
                                    {customer}
                                </th>
                            ))}
                            {/* Total header - spans 4 columns */}
                            <th className="total-header" colSpan="4">Total</th>
                        </tr>
                        {/* Second header row - Sub-column headers */}
                        <tr>
                            {/* Customer sub-columns */}
                            {data.customers.map((customer, customerIndex) => (
                                subColumns.map((subCol, subIndex) => (
                                    <th key={`sub-${customerIndex}-${subIndex}`} className="sub-column-header">
                                        {subCol.label}
                                    </th>
                                ))
                            ))}
                            {/* Total sub-columns */}
                            {subColumns.map((subCol, subIndex) => (
                                <th key={`total-sub-${subIndex}`} className="sub-total-header">
                                    {subCol.label}
                                </th>
                            ))}
                        </tr>
                    </thead>
                    <tbody>
                        {data.pivotTable.map((row, rowIndex) => (
                            <tr key={`row-${rowIndex}`} className="data-row">
                                {/* License SKU cell - FIRST */}
                                <td className="license-sku-cell">
                                    {row.license}
                                </td>
                                {/* PR Contract cell - SECOND, immediately after License SKU */}
                                <td className="pr-contract-cell">
                                    {row.prContract}
                                </td>
                                {/* Customer data cells */}
                                {data.customers.map((customer, customerIndex) => {
                                    const customerData = row.data[customer] || {};
                                    return subColumns.map((subCol, subIndex) => (
                                        <td key={`data-${customerIndex}-${subIndex}`} className="data-cell">
                                            {formatNumber(customerData[subCol.key] || 0, subCol.isPrice)}
                                        </td>
                                    ));
                                })}
                                {/* Row total cells */}
                                {subColumns.map((subCol, subIndex) => (
                                    <td key={`row-total-${subIndex}`} className="row-total">
                                        {formatNumber(row.rowTotals[subCol.key] || 0, subCol.isPrice)}
                                    </td>
                                ))}
                            </tr>
                        ))}
                    </tbody>
                    <tfoot>
                        <tr className="totals-row">
                            {/* Total label - FIRST */}
                            <td className="total-label">
                                <strong>Total</strong>
                            </td>
                            {/* Empty PR Contract cell - SECOND */}
                            <td className="pr-contract-total">
                                <strong></strong>
                            </td>
                            {/* Column totals */}
                            {data.customers.map((customer, customerIndex) => {
                                const customerTotals = data.columnTotals[customer] || {};
                                return subColumns.map((subCol, subIndex) => (
                                    <td key={`col-total-${customerIndex}-${subIndex}`} className="column-total">
                                        <strong>{formatNumber(customerTotals[subCol.key] || 0, subCol.isPrice)}</strong>
                                    </td>
                                ));
                            })}
                            {/* Grand totals */}
                            {subColumns.map((subCol, subIndex) => (
                                <td key={`grand-total-${subIndex}`} className="grand-total">
                                    <strong>{formatNumber(data.grandTotals[subCol.key] || 0, subCol.isPrice)}</strong>
                                </td>
                            ))}
                        </tr>
                    </tfoot>
                </table>
            </div>

            {/* Report Summary */}
            <div className="report-summary">
                <div className="summary-stats">
                    <div className="stat-item">
                        <span className="stat-label">Unique Customers:</span>
                        <span className="stat-value">{data.customers.length}</span>
                    </div>
                    <div className="stat-item">
                        <span className="stat-label">Unique License SKUs:</span>
                        <span className="stat-value">{data.licenses.length}</span>
                    </div>
                    <div className="stat-item">
                        <span className="stat-label">License-Contract Combinations:</span>
                        <span className="stat-value">{data.uniqueLicenseContracts || data.pivotTable.length}</span>
                    </div>
                    <div className="stat-item">
                        <span className="stat-label">Total Allocated Units:</span>
                        <span className="stat-value">{formatNumber(data.grandTotals.allocatedUnits)}</span>
                    </div>
                    <div className="stat-item">
                        <span className="stat-label">Total Cost:</span>
                        <span className="stat-value">{formatNumber(data.grandTotals.totalCost, true)}</span>
                    </div>
                </div>
            </div>

            {/* Refresh Button */}
            <div className="report-actions">
                <button onClick={loadData} className="refresh-button">
                    Refresh Data
                </button>
            </div>

            {/* Data Source Information Note - AT THE VERY BOTTOM */}
            <div className="data-source-note">
                <h3>📋 Data Source Information</h3>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '30px', marginBottom: '15px' }}>
                    <div>
                        <strong>📊 Source Table:</strong>
                        <br />
                        <code>x_hete_hex_sn_lice_customer_licenses_track</code>
                    </div>
                    <div>
                        <strong>🔍 Raw Filter Query:</strong>
                        <br />
                        <code>licenseISNOTEMPTY^customer.active=true^licenseNOT LIKEsample</code>
                    </div>
                </div>
                <div>
                    <strong>✅ Applied Filter Conditions:</strong>
                    <ul style={{ marginTop: '8px', marginBottom: '0', paddingLeft: '20px' }}>
                        <li><strong>License field must not be empty</strong> - Ensures all records have valid license references</li>
                        <li><strong>Customer must be active</strong> - Only includes data for active customers</li>
                        <li><strong>Excludes sample/test data</strong> - Filters out records with sample license data</li>
                    </ul>
                </div>
                <div style={{ marginTop: '10px', fontSize: '12px', color: '#6c757d' }}>
                    <em>💡 This report shows license allocation data that meets all the above criteria. 
                    The data is grouped by License SKU and PR Contract combinations, with pricing fields averaged and unit/cost fields summed.</em>
                </div>
            </div>
        </div>
    );
};

export default PivotTable;