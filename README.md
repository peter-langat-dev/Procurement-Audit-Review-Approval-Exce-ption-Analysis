# Procurement Audit Review

An audit exercise that reviews purchase orders for control risks. It uses Excel, and the same logic can be rebuilt in Power Query or DAX in Power BI.

## Objective

Review a procurement register and classify each purchase order (PO) using four audit checks:

1. **High-value review:** find high-value transactions.
2. **Approval review:** find POs with missing approvals.
3. **Documentation review:** find POs with missing supporting documents.
4. **Duplicate review:** find duplicate references.

Each PO then gets an **overall audit classification**.
Overall Audit Classification transactions must meet the following:				
	_ Amount less than Kes. 500000			
	_ Transaction have every proper documentation			
	_ transactions pass approval criteria			
	_ transactions are no duplicate of other			
<img width="321" height="101" alt="image" src="https://github.com/user-attachments/assets/67182bb6-5793-4a32-a13f-e5438e38a55d" />


## Dataset

**File:** `Procurement_Review.xlsx` (Excel table: `Procurement`, 5 records)

| Column | Type | Description |
|---|---|---|
| PO | Text | Purchase order number |
| Supplier | Text | Supplier name |
| Amount | Number | PO value |
| Approved | Text | `Yes` / `No` |
| Documents | Text | Supporting documents on file, `Yes` / `No` |
| Duplicate | Text | Duplicate reference flag, `Yes` / `No` |

### Sample data

| PO | Supplier | Amount | Approved | Documents | Duplicate |
|---|---|---:|---|---|---|
| PO001 | ABC Ltd | 150,000 | Yes | Yes | No |
| PO002 | XYZ Ltd | 650,000 | No | Yes | No |
| PO003 | Prime Ltd | 80,000 | Yes | No | No |
| PO004 | Global Ltd | 300,000 | Yes | Yes | Yes |
| PO005 | Alpha Ltd | 450,000 | Yes | Yes | No |

## Audit Tests
**Threshold**: My company policy states; "Flag amounts >500000 and require supervisor approval".
Set the high-value threshold to suit your policy. The examples use **500,000**.
**Classification rule** the workbook doesn't define the overall classification either. My High Risk / Review Required / Clear rule is an assumption, so change it if your audit policy differs.

| Test | Rule |
|---|---|
| High Value Review | `Amount >= 500,000` |
| Approval Review | `Approved = "No"` |
| Documentation Review | `Documents = "No"` |
| Duplicate References | `Duplicate = "Yes"` |

### Excel formulas

```excel
High Value Review:   =IF([@Amount]>=500000,"High Value","Normal")
Approval Review:     =IF([@Approved]="No","Missing Approval","OK")
Documentation:       =IF([@Documents]="No","Missing Documents","OK")
Duplicate Review:    =IF([@Duplicate]="Yes","Duplicate","OK")
```

### DAX version (calculated columns)

```dax
Overall Audit Classification =
VAR Issues =
    (Procurement[Amount] >= 500000)
    + (Procurement[Approved] = "No")
    + (Procurement[Documents] = "No")
    + (Procurement[Duplicate] = "Yes")
RETURN
    SWITCH(
        TRUE(),
        Issues >= 2, "High Risk",
        Issues = 1, "Review Required",
        "Clear"
    )
```

Adjust the classification rules to your audit policy.

## Results

Results use a 300,000 threshold and the risk rule above. Check them against your own workbook.

| PO | Flags raised | Classification |
|---|---|---|
| PO001 | None | Clear |
| PO002 | High value, missing approval | High Risk |
| PO003 | Missing documents | Review Required |
| PO004 | High value, duplicate reference | High Risk |
| PO005 | High value | Review Required |

## Key Findings

- PO002 (XYZ Ltd, 650,000) is the largest PO and has **no approval**.
- PO003 (Prime Ltd, 80,000) has **no supporting documents**.
- PO004 (Global Ltd, 300,000) is flagged as a **duplicate reference**.
- Four of the five POs are approved, but approval alone does not clear the other checks.

## Recommendations

- Block payment on any PO that has no approval.
- Require supporting documents before payment is released.
- Investigate PO004 before payment.
- Review high-value POs through a second approver.

## Tools

- Microsoft Excel
- Power BI Desktop, Power Query and DAX (optional extension)

## Repository Structure

## Author

Peter Langat | LinkedIn : www.linkedin.com/in/LangatPeter
