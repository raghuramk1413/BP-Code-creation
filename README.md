# SAP B1 Business Partner Fetcher

This is a C# console application for reading existing SAP Business One Business Partner master data from the `OCRD` table across one or more company databases.

## What it does

- Reads a list of active SAP B1 company databases from `appsettings.json`
- Connects to each configured SQL Server database
- Executes a read-only query against `OCRD`
- Prints Business Partner details including `CardCode`, `CardName`, `CardType`, `LicTradNum`, and `Country`

## Prerequisites

- .NET 8 SDK
- SQL Server access to the SAP B1 company database(s)

## Configuration

Edit `appsettings.json` and update the configured company database entries:

- `Name`: logical label for the company database
- `Server`: SQL Server host or instance
- `Database`: SAP B1 company database name
- `Environment`: e.g. `Prod`, `Test`
- `Active`: set to `true` to include the database
- `IntegratedSecurity`: `false` for SQL auth, `true` for Windows auth
- `Username` / `Password`: used when `IntegratedSecurity` is `false`
- `TrustServerCertificate`: set as needed for your SQL connection

## Run the application

1. Open the project in VS Code
2. Run `dotnet build`
3. Run `dotnet run`

## Generate Excel output without writing to SAP

If you want to validate new Business Partner details without creating them in SAP, add a file named `new-business-partner.json` or `new-business-partner.xlsx` in the project root.

For JSON input, use entries like this:

```json
[
  {
    "CompanyDatabase": "TEST_DE_HHG_TXNL_STG3",
    "BPType": "Direct Vendor",
    "CardName": "New Supplier Example",
    "CardType": "Supplier",
    "TaxId": "DE123456789",
    "Currency": "EUR",
    "PaymentTerms": "30",
    "PymntGroup": "30D",
    "Address": "Example Street 1, Berlin",
    "Country": "DE",
    "Phone": "+49 123 456 789",
    "Email": "new.supplier@example.com",
    "EmployeeSurname": "Kukkadapu"
  }
]
```

Then run `dotnet run` again. The application will:

- check the configured database for existing duplicates based on provided fields
- if the record does not already exist, generate a new `CardCode`
- if a duplicate exists, use the existing `CardCode`
- write the validation results to `generated-business-partners.xlsx`

For Excel input, create `new-business-partner.xlsx` in the project root and use the first worksheet with a header row containing these columns:

`CompanyDatabase`, `BPType`, `CardName`, `CardType`, `TaxId`, `Currency`, `PaymentTerms`, `PymntGroup`, `Address`, `Country`, `Phone`, `Email`, `MCode`, `EmployeeSurname`

Note: do not provide `CardCode` in the input file. The app will either return an existing code for duplicates or generate a new code using your BP type and supplied values.

The Excel file contains:

- `CompanyDatabase`
- `CardCode`
- `CardName`
- `CardType`
- `TaxId`
- `Currency`
- `PaymentTerms`
- `Address`
- `Country`
- `Phone`
- `Email`
- `Status`
- `DuplicateReason`

## Output

The console prints a summary of the Business Partners loaded from each configured company database and shows the fetched records.

## Notes

- This is a read-only SAP B1 data fetcher
- The query targets the `OCRD` table and can be extended for additional fields
- For production, keep credentials secure and use dedicated read-only SQL access
