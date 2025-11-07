/**
 * Service for fetching license report data from ServiceNow
 * Replicates the exact data structure from Combined Report with additional sub-columns
 */
export class LicenseReportService {
    constructor() {
        this.baseURL = '/api/now/table';
      
        this.tableName = 'x_hete_hex_sn_lice_customer_licenses_track';
        
        // Updated filter to include valid license references and exclude sample data
        this.reportFilter = 'licenseISNOTEMPTY^customer.active=true^licenseNOT LIKEsample';
    }

    /**
     * Fetch the license report data with the exact same structure as Combined Report
     * Now includes additional fields for sub-columns and PR Contract information
     */
    async fetchLicenseData() {
        try {
            const params = new URLSearchParams({
                sysparm_query: this.reportFilter,
                sysparm_fields: 'customer.name,customer.sys_id,license.license.name,license.license.sys_id,license.pr_contract,license.pr_contract.vendor_contract,license.pr_contract.number,license.licence_details,alloted_units,rpt_costxunits,cost_price_unit_v1,selling_price_unit,sys_id',
                sysparm_display_value: 'all',
                sysparm_limit: '1000'
            });

            const response = await fetch(`${this.baseURL}/${this.tableName}?${params}`, {
                method: 'GET',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json',
                    'X-UserToken': window.g_ck || ''
                }
            });

            if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
            }

            const data = await response.json();
            console.log('Raw API Response:', data.result);
            return this.processDataForPivotTable(data.result || []);
        } catch (error) {
            console.error('Error fetching license data:', error);
            throw error;
        }
    }

    /**
     * Process the raw data into pivot table format with sub-columns
     * Columns: Customer Names with sub-columns (Allocated Unit, Total Cost, Cost Price/Unit, Selling price/Unit)
     * Rows: License SKU + PR Contract combinations (each contract gets its own row)
     * Values: Aggregated values for each sub-column
     * IMPORTANT: Cost Price/Unit and Selling Price/Unit are AVERAGED, not SUMMED
     */
    processDataForPivotTable(rawData) {
        const customerMap = new Map();
        const licenseContractMap = new Map(); 
        const pivotData = new Map();

        console.log('Processing raw data:', rawData.length, 'records');

        // Process each record
        rawData.forEach((record, index) => {
            const customerName = record['customer.name']?.display_value || 'Unknown Customer';
            const customerSysId = record['customer.sys_id']?.value;
            const licenseName = record['license.license.name']?.display_value || 
                               record['license.licence_details']?.display_value || 'Unknown License';
            const licenseSysId = record['license.license.sys_id']?.value;
            
            // Get PR Contract information - now using the correct field path
            const prContractNumber = record['license.pr_contract.vendor_contract']?.display_value || 
                                   record['license.pr_contract.number']?.display_value ||
                                   record['license.pr_contract']?.display_value || 'No Contract';
            const prContractSysId = record['license.pr_contract']?.value || 'no-contract';
            
            console.log(`Record ${index + 1}:`, {
                customerName,
                licenseName,
                prContractNumber,
                costPriceUnit: record.cost_price_unit_v1?.value,
                sellingPriceUnit: record.selling_price_unit?.value
            });
            
            // Parse all the sub-column values
            const allocatedUnits = parseFloat(record.alloted_units?.value || 0);
            const totalCost = parseFloat(record.rpt_costxunits?.value || 0);
            const costPriceUnit = parseFloat(record.cost_price_unit_v1?.value || 0);
            const sellingPriceUnit = parseFloat(record.selling_price_unit?.value || 0);

            // Store unique customers
            if (customerSysId) {
                customerMap.set(customerSysId, customerName);
            }
            
            // Create unique license-contract combination key
            const licenseContractKey = `${licenseSysId || 'unknown'}|${prContractSysId}`;
            
            // Store unique license-contract combinations
            licenseContractMap.set(licenseContractKey, {
                licenseName,
                prContractNumber,
                licenseSysId: licenseSysId || 'unknown',
                prContractSysId
            });

            // Create pivot key for customer-license-contract combination
            const pivotKey = `${customerSysId}|${licenseContractKey}`;
            
            // UPDATED AGGREGATION LOGIC: Track record counts for averaging
            if (pivotData.has(pivotKey)) {
                const existing = pivotData.get(pivotKey);
                pivotData.set(pivotKey, {
                    // SUM: Allocated Units and Total Cost
                    allocatedUnits: existing.allocatedUnits + allocatedUnits,
                    totalCost: existing.totalCost + totalCost,
                    
                    // AVERAGE: Cost Price/Unit and Selling Price/Unit
                    costPriceUnitSum: existing.costPriceUnitSum + costPriceUnit,
                    sellingPriceUnitSum: existing.sellingPriceUnitSum + sellingPriceUnit,
                    recordCount: existing.recordCount + 1
                });
            } else {
                pivotData.set(pivotKey, {
                    // SUM: Allocated Units and Total Cost
                    allocatedUnits,
                    totalCost,
                    
                    // AVERAGE: Cost Price/Unit and Selling Price/Unit
                    costPriceUnitSum: costPriceUnit,
                    sellingPriceUnitSum: sellingPriceUnit,
                    recordCount: 1
                });
            }
        });

        console.log('Unique license-contract combinations:', licenseContractMap.size);

        // Convert to structured format
        const customers = Array.from(customerMap.entries()).map(([sysId, name]) => ({
            sysId,
            name
        })).sort((a, b) => a.name.localeCompare(b.name));

        const licenseContracts = Array.from(licenseContractMap.entries()).map(([key, data]) => ({
            key,
            ...data
        })).sort((a, b) => {
            // Sort by license name first, then by contract
            const licenseCompare = a.licenseName.localeCompare(b.licenseName);
            if (licenseCompare !== 0) return licenseCompare;
            return a.prContractNumber.localeCompare(b.prContractNumber);
        });

        // Build pivot table data structure
        const pivotTable = [];
        
        licenseContracts.forEach(licenseContract => {
            const row = {
                license: licenseContract.licenseName,
                prContract: licenseContract.prContractNumber,
                licenseSysId: licenseContract.licenseSysId,
                prContractSysId: licenseContract.prContractSysId,
                licenseContractKey: licenseContract.key,
                data: {},
                rowTotals: {
                    allocatedUnits: 0,
                    totalCost: 0,
                    costPriceUnitSum: 0,
                    sellingPriceUnitSum: 0,
                    recordCount: 0
                }
            };

            customers.forEach(customer => {
                const pivotKey = `${customer.sysId}|${licenseContract.key}`;
                const rawValues = pivotData.get(pivotKey);
                
                if (rawValues) {
                    // Calculate averages for pricing fields
                    const values = {
                        allocatedUnits: rawValues.allocatedUnits,
                        totalCost: rawValues.totalCost,
                        costPriceUnit: rawValues.recordCount > 0 ? rawValues.costPriceUnitSum / rawValues.recordCount : 0,
                        sellingPriceUnit: rawValues.recordCount > 0 ? rawValues.sellingPriceUnitSum / rawValues.recordCount : 0
                    };
                    
                    row.data[customer.name] = values;
                    
                    // Add to row totals (keep sums for averaging later)
                    row.rowTotals.allocatedUnits += rawValues.allocatedUnits;
                    row.rowTotals.totalCost += rawValues.totalCost;
                    row.rowTotals.costPriceUnitSum += rawValues.costPriceUnitSum;
                    row.rowTotals.sellingPriceUnitSum += rawValues.sellingPriceUnitSum;
                    row.rowTotals.recordCount += rawValues.recordCount;
                } else {
                    // No data for this customer-license-contract combination
                    row.data[customer.name] = {
                        allocatedUnits: 0,
                        totalCost: 0,
                        costPriceUnit: 0,
                        sellingPriceUnit: 0
                    };
                }
            });

            // Calculate row total averages for pricing fields
            const finalRowTotals = {
                allocatedUnits: row.rowTotals.allocatedUnits,
                totalCost: row.rowTotals.totalCost,
                costPriceUnit: row.rowTotals.recordCount > 0 ? row.rowTotals.costPriceUnitSum / row.rowTotals.recordCount : 0,
                sellingPriceUnit: row.rowTotals.recordCount > 0 ? row.rowTotals.sellingPriceUnitSum / row.rowTotals.recordCount : 0
            };
            
            row.rowTotals = finalRowTotals;

            // Include all rows to show all license-contract combinations
            pivotTable.push(row);
        });

        console.log('Pivot table rows:', pivotTable.length);

        // Calculate column totals with proper averaging
        const columnTotals = {};
        const grandTotals = {
            allocatedUnits: 0,
            totalCost: 0,
            costPriceUnitSum: 0,
            sellingPriceUnitSum: 0,
            recordCount: 0
        };

        customers.forEach(customer => {
            const customerTotals = {
                allocatedUnits: 0,
                totalCost: 0,
                costPriceUnitSum: 0,
                sellingPriceUnitSum: 0,
                recordCount: 0
            };
            
            // Sum up raw values for this customer across all license-contract combinations
            licenseContracts.forEach(licenseContract => {
                const pivotKey = `${customer.sysId}|${licenseContract.key}`;
                const rawValues = pivotData.get(pivotKey);
                
                if (rawValues) {
                    customerTotals.allocatedUnits += rawValues.allocatedUnits;
                    customerTotals.totalCost += rawValues.totalCost;
                    customerTotals.costPriceUnitSum += rawValues.costPriceUnitSum;
                    customerTotals.sellingPriceUnitSum += rawValues.sellingPriceUnitSum;
                    customerTotals.recordCount += rawValues.recordCount;
                }
            });
            
            // Calculate final averages for this customer
            const finalCustomerTotals = {
                allocatedUnits: customerTotals.allocatedUnits,
                totalCost: customerTotals.totalCost,
                costPriceUnit: customerTotals.recordCount > 0 ? customerTotals.costPriceUnitSum / customerTotals.recordCount : 0,
                sellingPriceUnit: customerTotals.recordCount > 0 ? customerTotals.sellingPriceUnitSum / customerTotals.recordCount : 0
            };
            
            columnTotals[customer.name] = finalCustomerTotals;
            
            // Add to grand totals
            grandTotals.allocatedUnits += customerTotals.allocatedUnits;
            grandTotals.totalCost += customerTotals.totalCost;
            grandTotals.costPriceUnitSum += customerTotals.costPriceUnitSum;
            grandTotals.sellingPriceUnitSum += customerTotals.sellingPriceUnitSum;
            grandTotals.recordCount += customerTotals.recordCount;
        });

        // Calculate final grand total averages
        const finalGrandTotals = {
            allocatedUnits: grandTotals.allocatedUnits,
            totalCost: grandTotals.totalCost,
            costPriceUnit: grandTotals.recordCount > 0 ? grandTotals.costPriceUnitSum / grandTotals.recordCount : 0,
            sellingPriceUnit: grandTotals.recordCount > 0 ? grandTotals.sellingPriceUnitSum / grandTotals.recordCount : 0
        };

        const result = {
            customers: customers.map(c => c.name),
            licenses: [...new Set(licenseContracts.map(lc => lc.licenseName))], 
            pivotTable,
            columnTotals,
            grandTotals: finalGrandTotals,
            rawDataCount: rawData.length,
            uniqueLicenseContracts: licenseContracts.length
        };

        console.log('Final processed data with averages:', result);
        return result;
    }

    /**
     * Get unique license SKUs from the report data
     */
    async getUniqueLicenses() {
        try {
            const data = await this.fetchLicenseData();
            return data.licenses;
        } catch (error) {
            console.error('Error fetching unique licenses:', error);
            throw error;
        }
    }

    /**
     * Get unique customers from the report data
     */
    async getUniqueCustomers() {
        try {
            const data = await this.fetchLicenseData();
            return data.customers;
        } catch (error) {
            console.error('Error fetching unique customers:', error);
            throw error;
        }
    }
}

export default LicenseReportService;