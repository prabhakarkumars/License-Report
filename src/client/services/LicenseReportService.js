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
     * Now includes additional fields for sub-columns, PR Contract information, and 4 new license fields
     */
    async fetchLicenseData() {
        try {
            const params = new URLSearchParams({
                sysparm_query: this.reportFilter,
                sysparm_fields: 'customer.name,customer.sys_id,license.license.name,license.license.sys_id,license.pr_contract,license.pr_contract.vendor_contract,license.pr_contract.number,license.licence_details,license.customer,license.customer.name,license.units,license.available_units_float,license.rpt_ims_cost,alloted_units,rpt_costxunits,cost_price_unit_v1,selling_price_unit,sys_id',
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
     * Rows: License SKU + PR Contract + 4 new license fields combinations
     * Values: Aggregated values for each sub-column with proper averaging for pricing fields
     */
    processDataForPivotTable(rawData) {
        const customerMap = new Map();
        const licenseContractMap = new Map(); // Changed to handle license-contract combinations
        const pivotData = new Map();

        console.log('Processing raw data:', rawData.length, 'records');

        // Process each record
        rawData.forEach((record, index) => {
            const customerName = record['customer.name']?.display_value || 'Unknown Customer';
            const customerSysId = record['customer.sys_id']?.value;
            const licenseName = record['license.license.name']?.display_value || 
                               record['license.licence_details']?.display_value || 'Unknown License';
            const licenseSysId = record['license.license.sys_id']?.value;
            
            // Get PR Contract information
            const prContractNumber = record['license.pr_contract.vendor_contract']?.display_value || 
                                   record['license.pr_contract.number']?.display_value ||
                                   record['license.pr_contract']?.display_value || 'No Contract';
            const prContractSysId = record['license.pr_contract']?.value || 'no-contract';
            
            // Get 4 new license fields
            const purchasedFor = record['license.customer.name']?.display_value || 
                               record['license.customer']?.display_value || 'Unknown';
            const totalPurchasedUnits = parseFloat(record['license.units']?.value || 0);
            const availableUnits = parseFloat(record['license.available_units_float']?.value || 0);
            const imsCost = parseFloat(record['license.rpt_ims_cost']?.value || 0);
            
            console.log(`Record ${index + 1}:`, {
                customerName,
                licenseName,
                prContractNumber,
                purchasedFor,
                totalPurchasedUnits,
                availableUnits,
                imsCost,
                licenseSysId,
                prContractSysId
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
            
            // Store unique license-contract combinations with new fields
            licenseContractMap.set(licenseContractKey, {
                licenseName,
                prContractNumber,
                purchasedFor,
                totalPurchasedUnits,
                availableUnits,
                imsCost,
                licenseSysId: licenseSysId || 'unknown',
                prContractSysId
            });

            // Create pivot key for customer-license-contract combination
            const pivotKey = `${customerSysId}|${licenseContractKey}`;
            
            // Aggregate values for same customer-license-contract combination
            // Track sums and counts for proper averaging of pricing fields
            if (pivotData.has(pivotKey)) {
                const existing = pivotData.get(pivotKey);
                pivotData.set(pivotKey, {
                    allocatedUnits: existing.allocatedUnits + allocatedUnits,
                    totalCost: existing.totalCost + totalCost,
                    costPriceUnitSum: existing.costPriceUnitSum + costPriceUnit,
                    sellingPriceUnitSum: existing.sellingPriceUnitSum + sellingPriceUnit,
                    recordCount: existing.recordCount + 1
                });
            } else {
                pivotData.set(pivotKey, {
                    allocatedUnits,
                    totalCost,
                    costPriceUnitSum: costPriceUnit,
                    sellingPriceUnitSum: sellingPriceUnit,
                    recordCount: 1
                });
            }
        });

        console.log('Unique license-contract combinations:', licenseContractMap.size);
        console.log('License-contract combinations:', Array.from(licenseContractMap.entries()));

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
                purchasedFor: licenseContract.purchasedFor,
                totalPurchasedUnits: licenseContract.totalPurchasedUnits,
                availableUnits: licenseContract.availableUnits,
                imsCost: licenseContract.imsCost,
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
                const rawValues = pivotData.get(pivotKey) || {
                    allocatedUnits: 0,
                    totalCost: 0,
                    costPriceUnitSum: 0,
                    sellingPriceUnitSum: 0,
                    recordCount: 0
                };
                
                // Calculate averages for pricing fields, keep sums for units and costs
                const values = {
                    allocatedUnits: rawValues.allocatedUnits,  // SUM (unchanged)
                    totalCost: rawValues.totalCost,            // SUM (unchanged)
                    costPriceUnit: rawValues.recordCount > 0 ? rawValues.costPriceUnitSum / rawValues.recordCount : 0,    // AVERAGE
                    sellingPriceUnit: rawValues.recordCount > 0 ? rawValues.sellingPriceUnitSum / rawValues.recordCount : 0  // AVERAGE
                };
                
                row.data[customer.name] = values;
                
                // Add to row totals (keep raw sums and counts for later averaging)
                row.rowTotals.allocatedUnits += values.allocatedUnits;
                row.rowTotals.totalCost += values.totalCost;
                row.rowTotals.costPriceUnitSum += rawValues.costPriceUnitSum;
                row.rowTotals.sellingPriceUnitSum += rawValues.sellingPriceUnitSum;
                row.rowTotals.recordCount += rawValues.recordCount;
            });

            // Calculate final averages for row totals
            if (row.rowTotals.recordCount > 0) {
                row.rowTotals.costPriceUnit = row.rowTotals.costPriceUnitSum / row.rowTotals.recordCount;
                row.rowTotals.sellingPriceUnit = row.rowTotals.sellingPriceUnitSum / row.rowTotals.recordCount;
            } else {
                row.rowTotals.costPriceUnit = 0;
                row.rowTotals.sellingPriceUnit = 0;
            }

            // Include all rows (even with zero data) to show all license-contract combinations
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
            
            pivotTable.forEach(row => {
                const values = row.data[customer.name] || {};
                const pivotKey = `${customer.sysId}|${row.licenseContractKey}`;
                const rawValues = pivotData.get(pivotKey) || { recordCount: 0, costPriceUnitSum: 0, sellingPriceUnitSum: 0 };
                
                customerTotals.allocatedUnits += values.allocatedUnits || 0;
                customerTotals.totalCost += values.totalCost || 0;
                customerTotals.costPriceUnitSum += rawValues.costPriceUnitSum || 0;
                customerTotals.sellingPriceUnitSum += rawValues.sellingPriceUnitSum || 0;
                customerTotals.recordCount += rawValues.recordCount || 0;
            });
            
            // Calculate averages for customer totals
            customerTotals.costPriceUnit = customerTotals.recordCount > 0 ? customerTotals.costPriceUnitSum / customerTotals.recordCount : 0;
            customerTotals.sellingPriceUnit = customerTotals.recordCount > 0 ? customerTotals.sellingPriceUnitSum / customerTotals.recordCount : 0;
            
            columnTotals[customer.name] = customerTotals;
            
            grandTotals.allocatedUnits += customerTotals.allocatedUnits;
            grandTotals.totalCost += customerTotals.totalCost;
            grandTotals.costPriceUnitSum += customerTotals.costPriceUnitSum;
            grandTotals.sellingPriceUnitSum += customerTotals.sellingPriceUnitSum;
            grandTotals.recordCount += customerTotals.recordCount;
        });

        // Calculate final grand total averages
        grandTotals.costPriceUnit = grandTotals.recordCount > 0 ? grandTotals.costPriceUnitSum / grandTotals.recordCount : 0;
        grandTotals.sellingPriceUnit = grandTotals.recordCount > 0 ? grandTotals.sellingPriceUnitSum / grandTotals.recordCount : 0;

        const result = {
            customers: customers.map(c => c.name),
            licenses: [...new Set(licenseContracts.map(lc => lc.licenseName))], // Unique license names only
            pivotTable,
            columnTotals,
            grandTotals,
            rawDataCount: rawData.length,
            uniqueLicenseContracts: licenseContracts.length
        };

        console.log('Final processed data:', result);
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