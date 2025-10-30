import '@servicenow/sdk/global';
import { Record } from '@servicenow/sdk/core';

// Sample license records that can be referenced by the customer license tracking records

// Microsoft Office 365 License
Record({
    $id: Now.ID['sample-license-1'],
    table: 'alm_license',
    data: {
        display_name: 'Microsoft Office 365 Business Standard',
        software_model: 'microsoft_office_365',
        rights: '1',
        start_date: '2024-01-01',
        end_date: '2024-12-31',
        active_to: '2024-12-31 23:59:59',
        license_metric: 'user',
        cost: '5000',
        company: '1d5545c0fb6256d09bcaf9ce45efdc66' // Accenture
    }
});

// Adobe Creative Suite License
Record({
    $id: Now.ID['sample-license-2'],
    table: 'alm_license',
    data: {
        display_name: 'Adobe Creative Suite Professional',
        software_model: 'adobe_creative_suite',
        rights: '1',
        start_date: '2024-01-01',
        end_date: '2024-12-31',
        active_to: '2024-12-31 23:59:59',
        license_metric: 'user',
        cost: '2500',
        company: '86c1f3193790200044e0bfc8bcbe5d95' // ACME Africa
    }
});

// Salesforce Professional License
Record({
    $id: Now.ID['sample-license-3'],
    table: 'alm_license',
    data: {
        display_name: 'Salesforce Professional',
        software_model: 'salesforce_professional',
        rights: '1',
        start_date: '2024-03-01',
        end_date: '2025-02-28',
        active_to: '2025-02-28 23:59:59',
        license_metric: 'user',
        cost: '3750',
        company: '1d5545c0fb6256d09bcaf9ce45efdc66' // Accenture
    }
});