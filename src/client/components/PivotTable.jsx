import React, { useState, useEffect } from 'react';
import LicenseReportService from '../services/LicenseReportService';
import './PivotTable.css';

/**
 * Pivot Table Component that replicates the exact Combined Report structure with sub-columns
 * Shows Customer Names as columns with 4 sub-columns each, License SKUs + PR Contracts + 4 License Fields as rows
 */
const PivotTable = () => {
    const [data, setData] = useState(null);
    const [loading, setLoading] = useState(true);
    const [error, setError] = useState(null);
    const [purchasedForFilter, setPurchasedForFilter] = useState('All');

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

    // Filter data based on Purchased For selection
    const getFilteredData = () => {
        if (!data || purchasedForFilter === 'All') {
            return data;
        }

        const filteredPivotTable = data.pivotTable.filter(row => {
            if (purchasedForFilter === 'EA') {
                return row.purchasedFor === 'EA';
            } else if (purchasedForFilter === 'Direct') {
                return row.purchasedFor !== 'EA';
            }
            return true;
        });

        // Recalculate totals for filtered data
        const columnTotals = {};
        const grandTotals = {
            allocatedUnits: 0,
            totalCost: 0,
            costPriceUnit: 0,
            sellingPriceUnit: 0
        };

        data.customers.forEach(customer => {
            const customerTotals = {
                allocatedUnits: 0,
                totalCost: 0,
                costPriceUnitSum: 0,
                sellingPriceUnitSum: 0,
                recordCount: 0
            };
            
            filteredPivotTable.forEach(row => {
                const values = row.data[customer] || {};
                customerTotals.allocatedUnits += values.allocatedUnits || 0;
                customerTotals.totalCost += values.totalCost || 0;
                if (values.costPriceUnit > 0) {
                    customerTotals.costPriceUnitSum += values.costPriceUnit;
                    customerTotals.recordCount++;
                }
                if (values.sellingPriceUnit > 0) {
                    customerTotals.sellingPriceUnitSum += values.sellingPriceUnit;
                }
            });
            
            columnTotals[customer] = {
                allocatedUnits: customerTotals.allocatedUnits,
                totalCost: customerTotals.totalCost,
                costPriceUnit: customerTotals.recordCount > 0 ? customerTotals.costPriceUnitSum / customerTotals.recordCount : 0,
                sellingPriceUnit: customerTotals.recordCount > 0 ? customerTotals.sellingPriceUnitSum / customerTotals.recordCount : 0
            };
            
            grandTotals.allocatedUnits += customerTotals.allocatedUnits;
            grandTotals.totalCost += customerTotals.totalCost;
        });

        // Calculate averages for grand totals
        const totalRecordCount = filteredPivotTable.length;
        if (totalRecordCount > 0) {
            let costPriceSum = 0, sellingPriceSum = 0, priceRecordCount = 0;
            filteredPivotTable.forEach(row => {
                if (row.rowTotals.costPriceUnit > 0) {
                    costPriceSum += row.rowTotals.costPriceUnit;
                    priceRecordCount++;
                }
                if (row.rowTotals.sellingPriceUnit > 0) {
                    sellingPriceSum += row.rowTotals.sellingPriceUnit;
                }
            });
            grandTotals.costPriceUnit = priceRecordCount > 0 ? costPriceSum / priceRecordCount : 0;
            grandTotals.sellingPriceUnit = priceRecordCount > 0 ? sellingPriceSum / priceRecordCount : 0;
        }

        return {
            ...data,
            pivotTable: filteredPivotTable,
            columnTotals,
            grandTotals,
            filteredCount: filteredPivotTable.length
        };
    };

    const filteredData = getFilteredData();

    // Get filter counts for display
    const getFilterCounts = () => {
        if (!data) return { all: 0, ea: 0, direct: 0 };
        
        const eaCount = data.pivotTable.filter(row => row.purchasedFor === 'EA').length;
        const directCount = data.pivotTable.filter(row => row.purchasedFor !== 'EA').length;
        
        return {
            all: data.pivotTable.length,
            ea: eaCount,
            direct: directCount
        };
    };

    const filterCounts = getFilterCounts();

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
        if (!filteredData || !filteredData.pivotTable) {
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
            const headerRow1 = ['License SKU', 'PR Contract', 'Purchased For', 'Total Purchased Units', 'Available Units', 'IMS Cost'];
            filteredData.customers.forEach(customer => {
                headerRow1.push(customer, '', '', '');
            });
            headerRow1.push('Total', '', '', '');
            excelData.push(headerRow1);

            const headerRow2 = ['', '', '', '', '', ''];
            filteredData.customers.forEach(() => {
                subColumns.forEach(subCol => {
                    headerRow2.push(subCol.label);
                });
            });
            subColumns.forEach(subCol => {
                headerRow2.push(subCol.label);
            });
            excelData.push(headerRow2);

            filteredData.pivotTable.forEach(row => {
                const dataRow = [
                    row.license, 
                    row.prContract, 
                    row.purchasedFor, 
                    row.totalPurchasedUnits || '',
                    row.availableUnits || '',
                    row.imsCost || ''
                ];
                filteredData.customers.forEach(customer => {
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

            const totalRow = ['Total', '', '', '', '', ''];
            filteredData.customers.forEach(customer => {
                const customerTotals = filteredData.columnTotals[customer] || {};
                subColumns.forEach(subCol => {
                    const value = customerTotals[subCol.key] || 0;
                    totalRow.push(value === 0 ? '' : value);
                });
            });
            subColumns.forEach(subCol => {
                const value = filteredData.grandTotals[subCol.key] || 0;
                totalRow.push(value === 0 ? '' : value);
            });
            excelData.push(totalRow);

            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.aoa_to_sheet(excelData);
            const colWidths = [{ wch: 50 }, { wch: 20 }, { wch: 20 }, { wch: 15 }, { wch: 15 }, { wch: 15 }];
            filteredData.customers.forEach(() => {
                colWidths.push({ wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 15 });
            });
            colWidths.push({ wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 15 });
            ws['!cols'] = colWidths;

            const merges = [];
            let colIndex = 6;
            filteredData.customers.forEach(() => {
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
            const filterSuffix = purchasedForFilter !== 'All' ? `_${purchasedForFilter}` : '';
            const filename = `Combined_Report${filterSuffix}_${dateStr}.xlsx`;
            XLSX.writeFile(wb, filename);
            alert('Excel file downloaded successfully!');

        } catch (error) {
            console.error('Error exporting to Excel:', error);
            alert('Failed to export to Excel. Please try again.');
        }
    };

    // MULTI-PAGE PDF EXPORT - TOTALS ONLY ON LAST PAGE
    const exportToPDF = () => {
        if (!filteredData || !filteredData.pivotTable) {
            alert('No data available to export');
            return;
        }

        try {
            const printWindow = window.open('', '_blank');
            
            if (!printWindow) {
                alert('Please allow pop-ups for PDF export to work');
                return;
            }

            const today = new Date();
            const dateStr = today.toLocaleDateString();
            const filterInfo = purchasedForFilter !== 'All' ? ` - ${purchasedForFilter} Filter Applied` : '';

            // Split customers into groups for multi-page layout (2 customers per page to fit properly)
            const customersPerPage = 2;
            const customerGroups = [];
            for (let i = 0; i < filteredData.customers.length; i += customersPerPage) {
                customerGroups.push(filteredData.customers.slice(i, i + customersPerPage));
            }

            let allPagesHTML = '';

            customerGroups.forEach((customerGroup, pageIndex) => {
                const isLastPage = pageIndex === customerGroups.length - 1;
                
                let pageHTML = `
                    <div class="page" ${isLastPage ? '' : 'style="page-break-after: always;"'}>
                        <div class="header">
                            <h1>Combined Report${filterInfo} - Page ${pageIndex + 1} of ${customerGroups.length}</h1>
                            <p>Generated on: ${dateStr} | Records: ${filteredData.pivotTable.length}</p>
                            <p>Customers on this page: ${customerGroup.join(', ')}</p>
                        </div>
                        
                        <table class="pivot-table">
                            <thead>
                                <tr>
                                    <th rowspan="2">License SKU</th>
                                    <th rowspan="2">PR Contract</th>
                                    <th rowspan="2">Purchased For</th>
                                    <th rowspan="2">Units</th>
                                    <th rowspan="2">Available</th>
                                    <th rowspan="2">IMS Cost</th>
                                    ${customerGroup.map(customer => 
                                        `<th colspan="4">${customer}</th>`
                                    ).join('')}
                                    ${isLastPage ? '<th colspan="4">Total</th>' : ''}
                                </tr>
                                <tr>
                                    ${customerGroup.map(() => 
                                        '<th>Allocated Units</th><th>Total Cost</th><th>Cost/Unit</th><th>Selling/Unit</th>'
                                    ).join('')}
                                    ${isLastPage ? '<th>Allocated Units</th><th>Total Cost</th><th>Cost/Unit</th><th>Selling/Unit</th>' : ''}
                                </tr>
                            </thead>
                            <tbody>
                `;

                filteredData.pivotTable.forEach(row => {
                    pageHTML += `
                        <tr>
                            <td class="license-column">${row.license}</td>
                            <td>${row.prContract}</td>
                            <td>${row.purchasedFor}</td>
                            <td>${formatNumber(row.totalPurchasedUnits)}</td>
                            <td>${formatNumber(row.availableUnits)}</td>
                            <td>${formatNumber(row.imsCost, true)}</td>
                    `;

                    customerGroup.forEach(customer => {
                        const customerData = row.data[customer] || {};
                        pageHTML += `
                            <td>${formatNumber(customerData.allocatedUnits || 0)}</td>
                            <td>${formatNumber(customerData.totalCost || 0, true)}</td>
                            <td>${formatNumber(customerData.costPriceUnit || 0, true)}</td>
                            <td>${formatNumber(customerData.sellingPriceUnit || 0, true)}</td>
                        `;
                    });

                    // Only add Total column on last page
                    if (isLastPage) {
                        pageHTML += `
                            <td>${formatNumber(row.rowTotals.allocatedUnits || 0)}</td>
                            <td>${formatNumber(row.rowTotals.totalCost || 0, true)}</td>
                            <td>${formatNumber(row.rowTotals.costPriceUnit || 0, true)}</td>
                            <td>${formatNumber(row.rowTotals.sellingPriceUnit || 0, true)}</td>
                        `;
                    }

                    pageHTML += `</tr>`;
                });

                // Add totals row for this page (customers on this page + grand total if last page)
                pageHTML += `
                                <tr class="totals-row">
                                    <td colspan="6"><strong>Totals</strong></td>
                `;

                customerGroup.forEach(customer => {
                    const customerTotals = filteredData.columnTotals[customer] || {};
                    pageHTML += `
                        <td><strong>${formatNumber(customerTotals.allocatedUnits || 0)}</strong></td>
                        <td><strong>${formatNumber(customerTotals.totalCost || 0, true)}</strong></td>
                        <td><strong>${formatNumber(customerTotals.costPriceUnit || 0, true)}</strong></td>
                        <td><strong>${formatNumber(customerTotals.sellingPriceUnit || 0, true)}</strong></td>
                    `;
                });

                // Only add Grand Total column on last page
                if (isLastPage) {
                    pageHTML += `
                        <td><strong>${formatNumber(filteredData.grandTotals.allocatedUnits || 0)}</strong></td>
                        <td><strong>${formatNumber(filteredData.grandTotals.totalCost || 0, true)}</strong></td>
                        <td><strong>${formatNumber(filteredData.grandTotals.costPriceUnit || 0, true)}</strong></td>
                        <td><strong>${formatNumber(filteredData.grandTotals.sellingPriceUnit || 0, true)}</strong></td>
                    `;
                }

                pageHTML += `
                                </tr>
                            </tbody>
                        </table>
                    </div>
                `;

                allPagesHTML += pageHTML;
            });

            // Simple multi-page HTML structure
            const printHTML = `
                <!DOCTYPE html>
                <html>
                <head>
                    <title>Combined Report${filterInfo} - ${dateStr}</title>
                    <style>
                        body { 
                            font-family: Arial, sans-serif; 
                            margin: 0; padding: 15px;
                            font-size: 8px;
                        }
                        .page { 
                            width: 100%; 
                            min-height: 100vh; 
                            padding: 10px 0; 
                        }
                        .header { 
                            text-align: center; 
                            margin-bottom: 15px; 
                            border-bottom: 1px solid #333;
                            padding-bottom: 8px;
                        }
                        .header h1 { 
                            margin: 0; 
                            color: #333; 
                            font-size: 14px;
                        }
                        .header p { 
                            margin: 3px 0; 
                            color: #666; 
                            font-size: 9px;
                        }
                        .pivot-table {
                            width: 100%;
                            border-collapse: collapse;
                            font-size: 6px;
                            margin-bottom: 15px;
                        }
                        .pivot-table th, .pivot-table td {
                            border: 1px solid #ddd;
                            padding: 2px;
                            text-align: center;
                            word-wrap: break-word;
                        }
                        .pivot-table th {
                            background-color: #f5f5f5;
                            font-weight: bold;
                            font-size: 5px;
                        }
                        .license-column {
                            text-align: left !important;
                            max-width: 120px;
                            font-size: 5px;
                        }
                        .totals-row {
                            background-color: #f0f0f0;
                            font-weight: bold;
                        }
                        @page {
                            size: A4 landscape;
                            margin: 0.4in;
                        }
                        @media print {
                            body { margin: 0; padding: 10px; }
                        }
                    </style>
                </head>
                <body>
                    ${allPagesHTML}
                    <script>
                        window.onload = function() {
                            window.print();
                        };
                    </script>
                </body>
                </html>
            `;

            printWindow.document.write(printHTML);
            printWindow.document.close();

            alert(`✅ PDF ready! ${customerGroups.length} pages with ALL customers included (Total column on last page only)`);

        } catch (error) {
            console.error('Error exporting to PDF:', error);
            alert('Failed to export to PDF. Please try again.');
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
                <div>
                    <h1 style={{ margin: '0 0 5px 0', color: '#333' }}>Combined Report</h1>
                    {purchasedForFilter !== 'All' && (
                        <p style={{ margin: '0', color: '#666', fontSize: '14px' }}>
                            Filter Applied: <strong>{purchasedForFilter}</strong> 
                            ({filteredData.filteredCount || filteredData.pivotTable.length} of {data.pivotTable.length} records)
                        </p>
                    )}
                </div>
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

            {/* Purchased For Filter Section */}
            <div className="filter-section">
                <h3 className="filter-title">🔍 Filter by Purchased For:</h3>
                <div className="filter-options">
                    <label className={`filter-option ${purchasedForFilter === 'All' ? 'active' : ''}`}>
                        <input
                            type="radio"
                            name="purchasedForFilter"
                            value="All"
                            checked={purchasedForFilter === 'All'}
                            onChange={(e) => setPurchasedForFilter(e.target.value)}
                        />
                        <span className="filter-label">📊 All ({filterCounts.all})</span>
                    </label>
                    <label className={`filter-option ${purchasedForFilter === 'EA' ? 'active' : ''}`}>
                        <input
                            type="radio"
                            name="purchasedForFilter"
                            value="EA"
                            checked={purchasedForFilter === 'EA'}
                            onChange={(e) => setPurchasedForFilter(e.target.value)}
                        />
                        <span className="filter-label">🏢 EA ({filterCounts.ea})</span>
                    </label>
                    <label className={`filter-option ${purchasedForFilter === 'Direct' ? 'active' : ''}`}>
                        <input
                            type="radio"
                            name="purchasedForFilter"
                            value="Direct"
                            checked={purchasedForFilter === 'Direct'}
                            onChange={(e) => setPurchasedForFilter(e.target.value)}
                        />
                        <span className="filter-label">🎯 Direct ({filterCounts.direct})</span>
                    </label>
                </div>
            </div>

            {/* Pivot Table with 6 License Columns */}
            <div className="pivot-table-wrapper">
                <table className="pivot-table">
                    <thead>
                        {/* First header row - Customer headers */}
                        <tr>
                            {/* 6 License columns - each spans 2 rows */}
                            <th className="license-sku-header" rowSpan="2">License SKU</th>
                            <th className="pr-contract-header" rowSpan="2">PR Contract</th>
                            <th className="purchased-for-header" rowSpan="2">Purchased For</th>
                            <th className="total-purchased-units-header" rowSpan="2">Total Purchased Units</th>
                            <th className="available-units-header" rowSpan="2">Available Units</th>
                            <th className="ims-cost-header" rowSpan="2">IMS Cost</th>
                            {/* Customer headers - each spans 4 columns */}
                            {filteredData.customers.map((customer, index) => (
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
                            {filteredData.customers.map((customer, customerIndex) => (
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
                        {filteredData.pivotTable.map((row, rowIndex) => (
                            <tr key={`row-${rowIndex}`} className="data-row">
                                {/* 6 License columns */}
                                <td className="license-sku-cell">
                                    {row.license}
                                </td>
                                <td className="pr-contract-cell">
                                    {row.prContract}
                                </td>
                                <td className="purchased-for-cell">
                                    {row.purchasedFor}
                                </td>
                                <td className="total-purchased-units-cell">
                                    {formatNumber(row.totalPurchasedUnits)}
                                </td>
                                <td className="available-units-cell">
                                    {formatNumber(row.availableUnits)}
                                </td>
                                <td className="ims-cost-cell">
                                    {formatNumber(row.imsCost, true)}
                                </td>
                                {/* Customer data cells */}
                                {filteredData.customers.map((customer, customerIndex) => {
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
                            {/* 6 License column totals */}
                            <td className="total-label">
                                <strong>Total</strong>
                            </td>
                            <td className="pr-contract-total">
                                <strong></strong>
                            </td>
                            <td className="purchased-for-total">
                                <strong></strong>
                            </td>
                            <td className="total-purchased-units-total">
                                <strong></strong>
                            </td>
                            <td className="available-units-total">
                                <strong></strong>
                            </td>
                            <td className="ims-cost-total">
                                <strong></strong>
                            </td>
                            {/* Column totals */}
                            {filteredData.customers.map((customer, customerIndex) => {
                                const customerTotals = filteredData.columnTotals[customer] || {};
                                return subColumns.map((subCol, subIndex) => (
                                    <td key={`col-total-${customerIndex}-${subIndex}`} className="column-total">
                                        <strong>{formatNumber(customerTotals[subCol.key] || 0, subCol.isPrice)}</strong>
                                    </td>
                                ));
                            })}
                            {/* Grand totals */}
                            {subColumns.map((subCol, subIndex) => (
                                <td key={`grand-total-${subIndex}`} className="grand-total">
                                    <strong>{formatNumber(filteredData.grandTotals[subCol.key] || 0, subCol.isPrice)}</strong>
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
                        <span className="stat-value">{filteredData.customers.length}</span>
                    </div>
                    <div className="stat-item">
                        <span className="stat-label">Unique License SKUs:</span>
                        <span className="stat-value">{filteredData.licenses.length}</span>
                    </div>
                    <div className="stat-item">
                        <span className="stat-label">License-Contract Combinations:</span>
                        <span className="stat-value">
                            {filteredData.filteredCount || filteredData.pivotTable.length}
                            {purchasedForFilter !== 'All' && ` (${purchasedForFilter})`}
                        </span>
                    </div>
                    <div className="stat-item">
                        <span className="stat-label">Total Allocated Units:</span>
                        <span className="stat-value">{formatNumber(filteredData.grandTotals.allocatedUnits)}</span>
                    </div>
                    <div className="stat-item">
                        <span className="stat-label">Total Cost:</span>
                        <span className="stat-value">{formatNumber(filteredData.grandTotals.totalCost, true)}</span>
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
                        {purchasedForFilter !== 'All' && (
                            <li><strong>Purchased For filter: {purchasedForFilter}</strong> - Shows only {purchasedForFilter} records</li>
                        )}
                    </ul>
                </div>
                <div style={{ marginTop: '10px', fontSize: '12px', color: '#6c757d' }}>
                    <em>💡 This report shows license allocation data with additional license purchase details. 
                    Data is grouped by License SKU and PR Contract combinations, with pricing fields averaged and unit/cost fields summed.</em>
                </div>
            </div>
        </div>
    );
};

export default PivotTable;