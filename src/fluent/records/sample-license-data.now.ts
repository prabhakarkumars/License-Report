import '@servicenow/sdk/global';
import { Record } from '@servicenow/sdk/core';

// Sample customer license tracking records for testing the dashboard
// Using existing customer companies: Accenture and ACME Africa

// Sample License Record 1 - Microsoft Office for Accenture
Record({
    $id: Now.ID['license-track-1'],
    table: 'x_hete_hex_sn_lice_customer_licenses_track',
    data: {
        customer: '1d5545c0fb6256d09bcaf9ce45efdc66', // Accenture
        alloted_units: '100',
        rpt_costxunits: '5000',
        cost_price_unit_v1: '50',
        selling_price_unit: '60',
        valid_from: '2024-01-01',
        valid_till: '2024-12-31',
        status: 'active',
        summary: 'Microsoft Office 365 licenses for Accenture',
        license: Now.ID['sample-license-1'], // Reference to Microsoft Office license
        purchased_for: '1d5545c0fb6256d09bcaf9ce45efdc66' // Same as customer for simplicity
    }
});

// Sample License Record 2 - Adobe Creative Suite for ACME Africa  
Record({
    $id: Now.ID['license-track-2'],
    table: 'x_hete_hex_sn_lice_customer_licenses_track',
    data: {
        customer: '86c1f3193790200044e0bfc8bcbe5d95', // ACME Africa
        alloted_units: '50',
        rpt_costxunits: '2500',
        cost_price_unit_v1: '45',
        selling_price_unit: '55',
        valid_from: '2024-01-01',
        valid_till: '2024-12-31',
        status: 'active',
        summary: 'Adobe Creative Suite licenses for ACME Africa',
        license: Now.ID['sample-license-2'], // Reference to Adobe license
        purchased_for: '86c1f3193790200044e0bfc8bcbe5d95'
    }
});

// Sample License Record 3 - More Microsoft Office for ACME Africa
Record({
    $id: Now.ID['license-track-3'],
    table: 'x_hete_hex_sn_lice_customer_licenses_track',
    data: {
        customer: '86c1f3193790200044e0bfc8bcbe5d95', // ACME Africa
        alloted_units: '75',
        rpt_costxunits: '3750',
        cost_price_unit_v1: '50',
        selling_price_unit: '60',
        valid_from: '2024-02-01',
        valid_till: '2025-01-31',
        status: 'active',
        summary: 'Additional Microsoft Office 365 licenses for ACME Africa',
        license: Now.ID['sample-license-1'], // Same license as record 1
        purchased_for: '86c1f3193790200044e0bfc8bcbe5d95'
    }
});

// Sample License Record 4 - Salesforce for Accenture
Record({
    $id: Now.ID['license-track-4'],
    table: 'x_hete_hex_sn_lice_customer_licenses_track',
    data: {
        customer: '1d5545c0fb6256d09bcaf9ce45efdc66', // Accenture
        alloted_units: '25',
        rpt_costxunits: '3750',
        cost_price_unit_v1: '150',
        selling_price_unit: '180',
        valid_from: '2024-03-01',
        valid_till: '2025-02-28',
        status: 'active',
        summary: 'Salesforce Professional licenses for Accenture',
        license: Now.ID['sample-license-3'], // Reference to Salesforce license
        purchased_for: '1d5545c0fb6256d09bcaf9ce45efdc66'
    }
});