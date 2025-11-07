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

    const exportToPDF = () => {
        alert('PDF export functionality - simplified for this update');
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
        </div>
    );
};

export default PivotTable;