"""Fictional, cross-referenced international exporter CRM demonstration records."""

import re
from copy import deepcopy
from datetime import date, timedelta


SAMPLE_DATA = {
    "Buyers": [
        ["BUY-000001", "Northstar Home Imports", "US", "Illinois", "Home textiles", "https://northstar.example", "Active", "Trade show", "USD", "OWN-01", "2026-03-02", "2026-12-20"],
        ["BUY-000002", "Willow & Finch Retail", "GB", "England", "Home retail", "https://willowfinch.example", "Active", "Referral", "GBP", "OWN-02", "2026-03-04", "2026-12-20"],
        ["BUY-000003", "Emirates Hospitality Supply", "AE", "Dubai", "Hospitality", "https://emiratesupply.example", "Active", "Inbound", "USD", "OWN-01", "2026-03-05", "2026-12-20"],
        ["BUY-000004", "Rheinland Hotel Group", "DE", "North Rhine-Westphalia", "Hospitality", "https://rheinland.example", "Active", "Trade show", "EUR", "OWN-03", "2026-03-07", "2026-12-20"],
        ["BUY-000005", "Harbour & Field Wholesale", "AU", "New South Wales", "Home retail", "https://harbourfield.example", "Prospect", "Website", "AUD", "OWN-02", "2026-03-10", "2026-12-20"],
        ["BUY-000006", "Maple Leaf Trading Co.", "CA", "Ontario", "Distribution", "https://mapleleaf.example", "Active", "Referral", "CAD", "OWN-03", "2026-03-12", "2026-12-20"],
        ["BUY-000007", "Maison du Coton", "FR", "Ile-de-France", "Home retail", "https://maisoncoton.example", "Prospect", "Inbound", "EUR", "OWN-01", "2026-03-15", "2026-12-20"],
        ["BUY-000008", "Sakura Living Partners", "JP", "Osaka", "Home retail", "https://sakura.example", "Prospect", "Trade directory", "JPY", "OWN-02", "2026-03-18", "2026-12-20"],
    ],
    "Contacts": [
        ["CON-000001", "BUY-000001", "Alex", "Morgan", "Procurement Director", "alex.morgan@northstar.example", "+1-202-555-0101", "Email", "Decision Maker", "Active", "2026-03-02", "2026-12-20"],
        ["CON-000002", "BUY-000001", "Jamie", "Lee", "Product Specialist", "jamie.lee@northstar.example", "+1-202-555-0102", "WhatsApp", "Technical", "Active", "2026-03-02", "2026-12-20"],
        ["CON-000003", "BUY-000002", "Harper", "Ellis", "Buying Manager", "harper.ellis@willowfinch.example", "+44-20-5555-0103", "Email", "Decision Maker", "Active", "2026-03-04", "2026-12-20"],
        ["CON-000004", "BUY-000002", "Rowan", "Taylor", "Assistant Buyer", "rowan.taylor@willowfinch.example", "+44-20-5555-0104", "Email", "Influencer", "Active", "2026-03-04", "2026-12-20"],
        ["CON-000005", "BUY-000003", "Noor", "Haddad", "Sourcing Lead", "noor.haddad@emiratesupply.example", "+971-4-555-0105", "WhatsApp", "Decision Maker", "Active", "2026-03-05", "2026-12-20"],
        ["CON-000006", "BUY-000004", "Lena", "Weber", "Category Manager", "lena.weber@rheinland.example", "+49-30-555-0106", "Email", "Decision Maker", "Active", "2026-03-07", "2026-12-20"],
        ["CON-000007", "BUY-000005", "Avery", "Clarke", "Import Manager", "avery.clarke@harbourfield.example", "+61-2-5550-0107", "Email", "Decision Maker", "Active", "2026-03-10", "2026-12-20"],
        ["CON-000008", "BUY-000005", "Quinn", "Reed", "Quality Lead", "quinn.reed@harbourfield.example", "+61-2-5550-0108", "WhatsApp", "Technical", "Active", "2026-03-10", "2026-12-20"],
        ["CON-000009", "BUY-000006", "Jordan", "Chen", "Purchasing Director", "jordan.chen@mapleleaf.example", "+1-416-555-0109", "Email", "Decision Maker", "Active", "2026-03-12", "2026-12-20"],
        ["CON-000010", "BUY-000007", "Camille", "Laurent", "Owner", "camille.laurent@maisoncoton.example", "+33-1-55-55-0110", "Email", "Decision Maker", "Active", "2026-03-15", "2026-12-20"],
        ["CON-000011", "BUY-000008", "Yuki", "Sato", "Merchandising Lead", "yuki.sato@sakura.example", "+81-6-5555-0111", "Email", "Decision Maker", "Active", "2026-03-18", "2026-12-20"],
        ["CON-000012", "BUY-000008", "Ren", "Ito", "Quality Coordinator", "ren.ito@sakura.example", "+81-6-5555-0112", "WhatsApp", "Technical", "Active", "2026-03-18", "2026-12-20"],
    ],
    "Products": [
        ["PRD-000001", "HT-101", "Organic Cotton Bath Towel", "Home Textiles", "piece", "USD", "12.00", "200", "Active", "TOWEL-ORGANIC", "2026-03-01", "2026-12-20"],
        ["PRD-000002", "HT-205", "Linen Table Runner", "Home Textiles", "piece", "GBP", "9.50", "120", "Active", "LINEN-RUNNER", "2026-03-01", "2026-12-20"],
        ["PRD-000003", "HT-330", "Waffle Spa Robe", "Hospitality", "piece", "USD", "24.00", "100", "Active", "ROBE-WAFFLE", "2026-03-01", "2026-12-20"],
        ["PRD-000004", "HT-414", "Recycled Cotton Cushion Cover", "Home Textiles", "piece", "EUR", "7.00", "250", "Active", "CUSHION-RECYCLED", "2026-03-01", "2026-12-20"],
        ["PRD-000005", "HT-520", "Lightweight Cotton Throw", "Home Textiles", "piece", "AUD", "15.00", "150", "Active", "THROW-LIGHT", "2026-03-01", "2026-12-20"],
        ["PRD-000006", "HT-608", "Stonewashed Linen Napkin Set", "Home Textiles", "piece", "CAD", "18.00", "100", "Active", "NAPKIN-LINEN", "2026-03-01", "2026-12-20"],
    ],
    "Leads": [
        ["LEAD-000001", "BUY-000001", "Spring hotel towel program", "Won", "None", "", "USD", "1", "0.75", "2026-06-30", "OWN-01", "", "", "", "", "2026-12-22", "2026-03-03", "2026-12-20", ""],
        ["LEAD-000002", "BUY-000002", "Linen table refresh", "Won", "None", "", "GBP", "1.27", "0.70", "2026-07-15", "OWN-02", "", "", "", "", "2026-12-23", "2026-03-05", "2026-12-20", ""],
        ["LEAD-000003", "BUY-000003", "Spa robe assortment", "Won", "None", "", "USD", "1", "0.80", "2026-08-01", "OWN-01", "", "", "", "", "2026-12-24", "2026-03-06", "2026-12-20", ""],
        ["LEAD-000004", "BUY-000004", "Recycled cushion launch", "Quoted", "Open Quotation", "", "EUR", "1.08", "0.45", "2027-01-20", "OWN-03", "QTV-000004", "", "", "", "TODAY", "2026-03-08", "2026-12-20", ""],
        ["LEAD-000005", "BUY-000005", "Summer throw collection", "Negotiation", "Open Quotation", "", "AUD", "0.66", "0.55", "2027-02-10", "OWN-02", "QTV-000005", "", "", "", "TODAY+7", "2026-03-11", "2026-12-20", ""],
        ["LEAD-000006", "BUY-000006", "Linen napkin assortment", "Quoted", "Open Quotation", "", "CAD", "0.74", "0.40", "2027-02-28", "OWN-03", "QTV-000006", "", "", "", "TODAY+20", "2026-03-13", "2026-12-20", ""],
        ["LEAD-000007", "BUY-000007", "Cotton towel private label", "New", "Lead Estimate", "12000", "EUR", "1.08", "0.25", "2027-03-15", "OWN-01", "", "", "", "", "TODAY-1", "2026-03-16", "2026-12-20", ""],
        ["LEAD-000008", "BUY-000008", "Japanese spa textile inquiry", "Qualified", "Lead Estimate", "900000", "JPY", "0.0067", "0.35", "2027-03-30", "OWN-02", "", "", "", "", "TODAY+4", "2026-03-19", "2026-12-20", ""],
        ["LEAD-000009", "BUY-000007", "Hospitality sample request", "Sample", "Lead Estimate", "7000", "EUR", "1.08", "0.50", "2027-01-31", "OWN-01", "", "", "", "", "TODAY-2", "2026-04-02", "2026-12-20", ""],
        ["LEAD-000010", "BUY-000004", "Additional room accessories", "On Hold", "Lead Estimate", "4000", "EUR", "1.08", "0.10", "2027-04-15", "OWN-03", "", "", "", "", "TODAY+23", "2026-04-05", "2026-12-20", ""],
    ],
    "LeadProductInterests": [
        ["LPI-000001", "LEAD-000001", "PRD-000001", "Ordered", "1000", "piece", "12.00", "USD", "High", "Initial towel program."],
        ["LPI-000002", "LEAD-000002", "PRD-000002", "Ordered", "600", "piece", "9.50", "GBP", "High", "Retail refresh."],
        ["LPI-000003", "LEAD-000003", "PRD-000003", "Ordered", "300", "piece", "24.00", "USD", "High", "Hospitality assortment."],
        ["LPI-000004", "LEAD-000004", "PRD-000004", "Quoted", "800", "piece", "7.00", "EUR", "Medium", "Recycled-fiber option."],
        ["LPI-000005", "LEAD-000005", "PRD-000005", "Quoted", "500", "piece", "15.00", "AUD", "Medium", "Summer range."],
        ["LPI-000006", "LEAD-000006", "PRD-000006", "Quoted", "400", "piece", "18.00", "CAD", "Medium", "Linen napkin set."],
        ["LPI-000007", "LEAD-000007", "PRD-000001", "Identified", "900", "piece", "11.50", "EUR", "Medium", "Private-label discussion."],
        ["LPI-000008", "LEAD-000008", "PRD-000003", "Identified", "250", "piece", "3200", "JPY", "Medium", "Spa range inquiry."],
        ["LPI-000009", "LEAD-000009", "PRD-000004", "Sampling", "200", "piece", "7.20", "EUR", "High", "Awaiting sample feedback."],
        ["LPI-000010", "LEAD-000010", "PRD-000002", "Identified", "300", "piece", "9.20", "EUR", "Low", "Paused until next season."],
        ["LPI-000011", "LEAD-000001", "PRD-000003", "Identified", "120", "piece", "24.50", "USD", "Low", "Possible second category."],
        ["LPI-000012", "LEAD-000005", "PRD-000001", "Identified", "180", "piece", "15.00", "AUD", "Low", "Related towel opportunity."],
    ],
    "Activities": [
        ["ACT-000001", "Email", "Send replenishment check-in", "TODAY-2", "", "", "OWN-01", "BUY-000001", "CON-000001", "LEAD-000001", "QTS-000001", "", "Confirm next-season towel estimate.", "2026-12-17"],
        ["ACT-000002", "Call", "Review samples and specifications", "TODAY", "", "", "OWN-02", "BUY-000002", "CON-000003", "LEAD-000002", "QTS-000002", "", "Ask about preferred linen shades.", "2026-12-19"],
        ["ACT-000003", "Task", "Prepare product comparison", "TODAY+7", "", "", "OWN-03", "BUY-000004", "CON-000006", "LEAD-000004", "QTS-000004", "", "Compare recycled fiber options.", "2026-12-19"],
        ["ACT-000004", "Email", "Confirm delivery feedback", "TODAY+16", "", "", "OWN-02", "BUY-000005", "CON-000007", "LEAD-000005", "QTS-000005", "", "Request feedback on throw sample.", "2026-12-20"],
        ["ACT-000005", "Meeting", "Seasonal assortment review", "2026-12-16", "2026-12-16", "Completed; next review in January.", "OWN-01", "BUY-000003", "CON-000005", "LEAD-000003", "QTS-000003", "ORD-000004", "Schedule January review.", "2026-12-15"],
        ["ACT-000006", "Note", "Record sample preference", "", "", "Prefers neutral colors.", "OWN-03", "BUY-000006", "CON-000009", "LEAD-000006", "", "", "Share updated color card.", "2026-12-19"],
        ["ACT-000007", "Email", "Send company introduction", "TODAY-1", "", "", "OWN-01", "BUY-000007", "CON-000010", "LEAD-000007", "", "", "Share approved catalog link.", "2026-12-18"],
        ["ACT-000008", "Call", "Check preferred shipping unit", "TODAY+4", "", "", "OWN-02", "BUY-000008", "CON-000011", "LEAD-000008", "", "", "Confirm unit and target order size.", "2026-12-19"],
        ["ACT-000009", "Task", "Review sample feedback", "TODAY-2", "", "", "OWN-01", "BUY-000007", "CON-000010", "LEAD-000009", "", "", "Record feedback in SampleTracker.", "2026-12-18"],
        ["ACT-000010", "Email", "Seasonal reactivation", "TODAY+23", "", "", "OWN-03", "BUY-000004", "CON-000006", "LEAD-000010", "", "", "Ask whether requirements have changed.", "2026-12-20"],
        ["ACT-000011", "Meeting", "Discuss repeat order quantities", "TODAY+2", "", "", "OWN-01", "BUY-000001", "CON-000002", "LEAD-000001", "QTS-000001", "ORD-000002", "Prepare repeat-order capacity summary.", "2026-12-20"],
        ["ACT-000012", "Email", "Send order confirmation copy", "TODAY+1", "", "", "OWN-02", "BUY-000002", "CON-000004", "LEAD-000002", "QTS-000002", "ORD-000003", "Confirm receipt of order details.", "2026-12-20"],
    ],
    "SampleTracker": [
        ["SMP-000001", "BUY-000001", "LEAD-000001", "PRD-000001", "Color swatch", "2", "piece", "2026-12-18", "", "", "", "8.00", "USD", "Requested", "", "", "", "OWN-01", "Demo request; not yet dispatched."],
        ["SMP-000002", "BUY-000002", "LEAD-000002", "PRD-000002", "Fabric sample", "3", "piece", "2026-12-10", "2026-12-14", "Demo Parcel", "DEMO-GB-001", "12.00", "GBP", "Dispatched", "", "", "", "OWN-02", "Fictional tracking reference."],
        ["SMP-000003", "BUY-000003", "LEAD-000003", "PRD-000003", "Fit sample", "1", "piece", "2026-12-08", "2026-12-11", "Demo Express", "DEMO-AE-002", "28.00", "USD", "Delivered", "2026-12-16", "Received in good condition.", "", "OWN-01", "Tracking is reference-only."],
        ["SMP-000004", "BUY-000004", "LEAD-000004", "PRD-000004", "Material swatch", "4", "piece", "2026-12-05", "2026-12-08", "Demo Parcel", "DEMO-DE-003", "16.00", "EUR", "Approved", "2026-12-17", "Approved recycled texture.", "", "OWN-03", "Buyer approved for quotation."],
        ["SMP-000005", "BUY-000001", "LEAD-000001", "PRD-000001", "Pre-production sample", "1", "piece", "2026-11-20", "2026-11-24", "Demo Express", "DEMO-US-004", "12.00", "USD", "Converted", "2026-11-28", "Accepted; related repeat order.", "ORD-000001", "OWN-01", "Fictional demonstration record."],
        ["SMP-000006", "BUY-000002", "LEAD-000002", "PRD-000002", "Color sample", "2", "piece", "2026-11-22", "2026-11-25", "Demo Parcel", "DEMO-GB-005", "9.00", "GBP", "Converted", "2026-11-30", "Approved for first order.", "ORD-000003", "OWN-02", "Fictional demonstration record."],
    ],
    "QuotationSeries": [
        ["QTS-000001", "BUY-000001", "LEAD-000001", "CON-000001", "Open", "OWN-01", "2026-05-01", "2026-12-20", "", ""],
        ["QTS-000002", "BUY-000002", "LEAD-000002", "CON-000003", "Open", "OWN-02", "2026-05-08", "2026-12-20", "", ""],
        ["QTS-000003", "BUY-000003", "LEAD-000003", "CON-000005", "Open", "OWN-01", "2026-05-15", "2026-12-20", "", ""],
        ["QTS-000004", "BUY-000004", "LEAD-000004", "CON-000006", "Open", "OWN-03", "2026-06-02", "2026-12-20", "", ""],
        ["QTS-000005", "BUY-000005", "LEAD-000005", "CON-000007", "Open", "OWN-02", "2026-06-10", "2026-12-20", "", ""],
        ["QTS-000006", "BUY-000006", "LEAD-000006", "CON-000009", "Open", "OWN-03", "2026-06-18", "2026-12-20", "", ""],
    ],
    "QuotationVersions": [
        ["QTV-000001", "QTS-000001", "1", "Accepted", "2026-05-01", "2027-01-31", "USD", "USD", "FX-000001", "1", "2026-04-30", "Demo reference rate", "2026-05-01", "", "", "No", ""],
        ["QTV-000002", "QTS-000002", "1", "Accepted", "2026-05-08", "2027-02-07", "GBP", "USD", "FX-000002", "1.27", "2026-05-07", "Demo reference rate", "2026-05-08", "", "", "No", ""],
        ["QTV-000003", "QTS-000003", "1", "Accepted", "2026-05-15", "2027-02-14", "USD", "USD", "FX-000003", "1", "2026-05-14", "Demo reference rate", "2026-05-15", "", "", "No", ""],
        ["QTV-000004", "QTS-000004", "1", "Submitted", "2026-06-02", "2027-03-01", "EUR", "USD", "FX-000004", "1.08", "2026-06-01", "Demo reference rate", "2026-06-02", "", "", "Yes", ""],
        ["QTV-000005", "QTS-000005", "1", "Submitted", "2026-06-10", "2027-03-09", "AUD", "USD", "FX-000005", "0.66", "2026-06-09", "Demo reference rate", "2026-06-10", "", "", "Yes", ""],
        ["QTV-000006", "QTS-000006", "1", "Submitted", "2026-06-18", "2027-03-17", "CAD", "USD", "FX-000006", "0.74", "2026-06-17", "Demo reference rate", "2026-06-18", "", "", "Yes", ""],
    ],
    "QuotationVersionLines": [
        ["QVL-000001", "QTV-000001", "QSL-000001", "PRD-000001", "1000", "piece", "piece", "1", "", "12.00", "", "", "FixedSeparateApportioned", "Active", "", ""],
        ["QVL-000002", "QTV-000002", "QSL-000002", "PRD-000002", "600", "piece", "piece", "1", "", "9.50", "", "", "FixedSeparateApportioned", "Active", "", ""],
        ["QVL-000003", "QTV-000003", "QSL-000003", "PRD-000003", "300", "piece", "piece", "1", "", "24.00", "", "", "FixedSeparateApportioned", "Active", "", ""],
        ["QVL-000004", "QTV-000004", "QSL-000004", "PRD-000004", "800", "piece", "piece", "1", "", "7.00", "", "", "FixedSeparateApportioned", "Active", "", ""],
        ["QVL-000005", "QTV-000005", "QSL-000005", "PRD-000005", "500", "piece", "piece", "1", "", "15.00", "", "", "FixedSeparateApportioned", "Active", "", ""],
        ["QVL-000006", "QTV-000006", "QSL-000006", "PRD-000006", "400", "piece", "piece", "1", "", "18.00", "", "", "FixedSeparateApportioned", "Active", "", ""],
    ],
    "AllocationPools": [
        ["QSL-000001", "QTS-000001", "PRD-000001", "piece", "TOWEL-ORGANIC", "Organic cotton bath towel; agreed sample scope.", "Active", "", "", "", "QTV-000001", "", "", "", "", "", "", "", "", "FixedSeparateApportioned"],
        ["QSL-000002", "QTS-000002", "PRD-000002", "piece", "LINEN-RUNNER", "Linen table runner; agreed retail specification.", "Active", "", "", "", "QTV-000002", "", "", "", "", "", "", "", "", "FixedSeparateApportioned"],
        ["QSL-000003", "QTS-000003", "PRD-000003", "piece", "ROBE-WAFFLE", "Waffle spa robe; agreed hospitality specification.", "Active", "", "", "", "QTV-000003", "", "", "", "", "", "", "", "", "FixedSeparateApportioned"],
        ["QSL-000004", "QTS-000004", "PRD-000004", "piece", "CUSHION-RECYCLED", "Recycled cotton cushion cover.", "Active", "", "", "", "QTV-000004", "", "", "", "", "", "", "", "", "FixedSeparateApportioned"],
        ["QSL-000005", "QTS-000005", "PRD-000005", "piece", "THROW-LIGHT", "Lightweight cotton throw.", "Active", "", "", "", "QTV-000005", "", "", "", "", "", "", "", "", "FixedSeparateApportioned"],
        ["QSL-000006", "QTS-000006", "PRD-000006", "piece", "NAPKIN-LINEN", "Stonewashed linen napkin set.", "Active", "", "", "", "QTV-000006", "", "", "", "", "", "", "", "", "FixedSeparateApportioned"],
    ],
    "AcceptanceHistory": [
        ["ACC-000001", "QTS-000001", "QTV-000001", "Accepted", "1", "2026-05-10T10:00:00", "OWN-01", "Email", "Customer acceptance recorded for demo.", "", "", "", "DEMO-APPROVER", "", ""],
        ["ACC-000002", "QTS-000002", "QTV-000002", "Accepted", "1", "2026-05-17T11:00:00", "OWN-02", "Email", "Customer acceptance recorded for demo.", "", "", "", "DEMO-APPROVER", "", ""],
        ["ACC-000003", "QTS-000003", "QTV-000003", "Accepted", "1", "2026-05-22T09:30:00", "OWN-01", "Email", "Customer acceptance recorded for demo.", "", "", "", "DEMO-APPROVER", "", ""],
    ],
    "ExchangeRateSnapshots": [
        ["FX-000001", "USD", "USD", "1", "2026-04-30", "Demo reference rate", "2026-04-30T12:00:00", "DEMO-FINANCE", "Historical"],
        ["FX-000002", "GBP", "USD", "1.27", "2026-05-07", "Demo reference rate", "2026-05-07T12:00:00", "DEMO-FINANCE", "Historical"],
        ["FX-000003", "USD", "USD", "1", "2026-05-14", "Demo reference rate", "2026-05-14T12:00:00", "DEMO-FINANCE", "Historical"],
        ["FX-000004", "EUR", "USD", "1.08", "2026-06-01", "Demo reference rate", "2026-06-01T12:00:00", "DEMO-FINANCE", "Historical"],
        ["FX-000005", "AUD", "USD", "0.66", "2026-06-09", "Demo reference rate", "2026-06-09T12:00:00", "DEMO-FINANCE", "Historical"],
        ["FX-000006", "CAD", "USD", "0.74", "2026-06-17", "Demo reference rate", "2026-06-17T12:00:00", "DEMO-FINANCE", "Historical"],
    ],
    "UnitConversionSnapshots": [
        ["UC-000001", "PRD-000001", "piece", "piece", "1", "2026-03-01", "2026-03-01T09:00:00", "DEMO-OPS", "Historical"],
        ["UC-000002", "PRD-000002", "piece", "piece", "1", "2026-03-01", "2026-03-01T09:00:00", "DEMO-OPS", "Historical"],
        ["UC-000003", "PRD-000003", "piece", "piece", "1", "2026-03-01", "2026-03-01T09:00:00", "DEMO-OPS", "Historical"],
        ["UC-000004", "PRD-000004", "piece", "piece", "1", "2026-03-01", "2026-03-01T09:00:00", "DEMO-OPS", "Historical"],
        ["UC-000005", "PRD-000005", "piece", "piece", "1", "2026-03-01", "2026-03-01T09:00:00", "DEMO-OPS", "Historical"],
        ["UC-000006", "PRD-000006", "piece", "piece", "1", "2026-03-01", "2026-03-01T09:00:00", "DEMO-OPS", "Historical"],
    ],
    "QuoteCharges": [
        ["QCH-000001", "QTV-000001", "Export packing", "FixedSeparateApportioned", "80.00", "USD", "", "", "2026-05-01"],
        ["QCH-000002", "QTV-000002", "Export packing", "FixedSeparateApportioned", "45.00", "GBP", "", "", "2026-05-08"],
        ["QCH-000003", "QTV-000003", "Export documentation", "FixedSeparateApportioned", "60.00", "USD", "", "", "2026-05-15"],
        ["QCH-000004", "QTV-000004", "Export packing", "FixedSeparateApportioned", "35.00", "EUR", "", "", "2026-06-02"],
        ["QCH-000005", "QTV-000005", "Export packing", "FixedSeparateApportioned", "50.00", "AUD", "", "", "2026-06-10"],
        ["QCH-000006", "QTV-000006", "Export documentation", "FixedSeparateApportioned", "40.00", "CAD", "", "", "2026-06-18"],
    ],
    "QuoteLineChargeShares": [
        ["QLCS-000001", "QCH-000001", "QTV-000001", "QVL-000001", "QSL-000001", "", "", "", "", "", "", "", "Positive merchandise value snapshot", "2026-05-01"],
        ["QLCS-000002", "QCH-000002", "QTV-000002", "QVL-000002", "QSL-000002", "", "", "", "", "", "", "", "Positive merchandise value snapshot", "2026-05-08"],
        ["QLCS-000003", "QCH-000003", "QTV-000003", "QVL-000003", "QSL-000003", "", "", "", "", "", "", "", "Positive merchandise value snapshot", "2026-05-15"],
        ["QLCS-000004", "QCH-000004", "QTV-000004", "QVL-000004", "QSL-000004", "", "", "", "", "", "", "", "Positive merchandise value snapshot", "2026-06-02"],
        ["QLCS-000005", "QCH-000005", "QTV-000005", "QVL-000005", "QSL-000005", "", "", "", "", "", "", "", "Positive merchandise value snapshot", "2026-06-10"],
        ["QLCS-000006", "QCH-000006", "QTV-000006", "QVL-000006", "QSL-000006", "", "", "", "", "", "", "", "Positive merchandise value snapshot", "2026-06-18"],
    ],
    "Orders": [
        ["ORD-000001", "BUY-000001", "QTS-000001", "QTV-000001", "ACC-000001", "QTV-000001", "Confirmed", "2026-06-01", "USD", "USD", "FX-000001", "1", "2026-04-30", "Demo reference rate", "", "", "2026-06-01T10:00:00", "OWN-01", "", ""],
        ["ORD-000002", "BUY-000001", "QTS-000001", "QTV-000001", "ACC-000001", "QTV-000001", "Confirmed", "2026-08-15", "USD", "USD", "FX-000001", "1", "2026-04-30", "Demo reference rate", "", "", "2026-08-15T10:00:00", "OWN-01", "", ""],
        ["ORD-000003", "BUY-000002", "QTS-000002", "QTV-000002", "ACC-000002", "QTV-000002", "Confirmed", "2026-06-10", "GBP", "USD", "FX-000002", "1.27", "2026-05-07", "Demo reference rate", "", "", "2026-06-10T11:00:00", "OWN-02", "", ""],
        ["ORD-000004", "BUY-000003", "QTS-000003", "QTV-000003", "ACC-000003", "QTV-000003", "Confirmed", "2026-06-20", "USD", "USD", "FX-000003", "1", "2026-05-14", "Demo reference rate", "", "", "2026-06-20T09:00:00", "OWN-01", "", ""],
    ],
    "OrderLines": [
        ["ORL-000001", "ORD-000001", "PRD-000001", "400", "piece", "piece", "1", "", "12.00", "", "", "Active", "", "", "", ""],
        ["ORL-000002", "ORD-000002", "PRD-000001", "250", "piece", "piece", "1", "", "12.00", "", "", "Active", "", "", "", ""],
        ["ORL-000003", "ORD-000003", "PRD-000002", "300", "piece", "piece", "1", "", "9.50", "", "", "Active", "", "", "", ""],
        ["ORL-000004", "ORD-000004", "PRD-000003", "200", "piece", "piece", "1", "", "24.00", "", "", "Active", "", "", "", ""],
    ],
    "Allocations": [
        ["ALC-000001", "ORD-000001", "ORL-000001", "QTS-000001", "QTV-000001", "QVL-000001", "QSL-000001", "400", "12.00", "", "32.00", "Confirmed", "2026-06-01T10:00:00", "", "", ""],
        ["ALC-000002", "ORD-000002", "ORL-000002", "QTS-000001", "QTV-000001", "QVL-000001", "QSL-000001", "250", "12.00", "", "20.00", "Confirmed", "2026-08-15T10:00:00", "", "", ""],
        ["ALC-000003", "ORD-000003", "ORL-000003", "QTS-000002", "QTV-000002", "QVL-000002", "QSL-000002", "300", "9.50", "", "22.50", "Confirmed", "2026-06-10T11:00:00", "", "", ""],
        ["ALC-000004", "ORD-000004", "ORL-000004", "QTS-000003", "QTV-000003", "QVL-000003", "QSL-000003", "200", "24.00", "", "40.00", "Confirmed", "2026-06-20T09:00:00", "", "", ""],
    ],
    "OrderCharges": [
        ["OCH-000001", "ORD-000001", "Export packing", "32.00", "USD", "FixedSeparateApportioned", "2026-06-01T10:00:00"],
        ["OCH-000002", "ORD-000002", "Export packing", "20.00", "USD", "FixedSeparateApportioned", "2026-08-15T10:00:00"],
        ["OCH-000003", "ORD-000003", "Export packing", "22.50", "GBP", "FixedSeparateApportioned", "2026-06-10T11:00:00"],
        ["OCH-000004", "ORD-000004", "Export documentation", "40.00", "USD", "FixedSeparateApportioned", "2026-06-20T09:00:00"],
    ],
}


def build_sample_data(today: date | None = None) -> dict[str, list[list[str]]]:
    reference_date = today or date.today()
    data = deepcopy(SAMPLE_DATA)
    for rows in data.values():
        for row in rows:
            for index, value in enumerate(row):
                match = re.fullmatch(r"TODAY(?:([+-])(\d+))?", value)
                if match:
                    offset = int(match.group(2) or 0)
                    if match.group(1) == "-":
                        offset *= -1
                    row[index] = (reference_date + timedelta(days=offset)).isoformat()
    return data
