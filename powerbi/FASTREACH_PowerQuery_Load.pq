// =====================================================================
//  FASTREACH DELIVERY — MINI ERP  ::  POWER QUERY LOAD SCRIPTS
//
//  These are OPTIONAL. In Power BI Desktop, "Get data > Excel > pick the
//  workbook > tick the 13 sheets > Load" already loads every table.
//  Use these queries when you want the columns typed correctly from the
//  first second (dates as dates, money as decimal) and the header row
//  promoted, instead of fixing types by hand in the Power Query editor.
//
//  HOW TO USE (once per table)
//    1. Home > Transform data > Advanced Editor.
//    2. Replace everything in the window with ONE block below (from "let"
//       to the closing "in"), and press Done.
//    3. Rename the query (right panel) to the name in the block header,
//       e.g. Orders, COD, Revenue ...
//
//  Do the parameter query FIRST (block 00), because every other query
//  uses it for the file path. Set the path once there and you are done.
// =====================================================================


// =====================================================================
// 00. QUERY NAME: ExcelPath      (a parameter, paste this one first)
//     Change the string to where the workbook sits on your laptop.
// =====================================================================
"C:\FASTREACH\Saudi_Delivery_Mini_ERP_Pro.xlsx"
    meta [ IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true ]


// =====================================================================
// 01. QUERY NAME: Customers
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Customers", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "CustomerID",   type text },
        { "CustomerName", type text },
        { "Type",         type text },
        { "City",         type text },
        { "BillingModel", type text },
        { "Status",       type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [CustomerID] <> null and [CustomerID] <> "" )
in
    Rows


// =====================================================================
// 02. QUERY NAME: Drivers
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Drivers", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "DriverID",    type text },
        { "DriverName",  type text },
        { "Phone",       type text },
        { "City",        type text },
        { "VehicleID",   type text },
        { "VehicleType", type text },
        { "Status",      type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [DriverID] <> null and [DriverID] <> "" )
in
    Rows


// =====================================================================
// 03. QUERY NAME: Vehicles
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Vehicles", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "VehicleID",          type text },
        { "VehicleType",        type text },
        { "AssignedDriver",     type text },
        { "City",               type text },
        { "MonthlyFuelBudget",  type number },
        { "Status",             type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [VehicleID] <> null and [VehicleID] <> "" )
in
    Rows


// =====================================================================
// 04. QUERY NAME: Accounts
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Accounts", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "AccountCode", type text },
        { "AccountName", type text },
        { "AccountType", type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [AccountCode] <> null and [AccountCode] <> "" )
in
    Rows


// =====================================================================
// 05. QUERY NAME: Orders
//     OrderTime stays text ("17:56"); DeliveryMinutes is blank for
//     failed / returned orders, which is why it is a nullable whole number.
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Orders", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "OrderID",         type text },
        { "OrderDate",       type date },
        { "OrderTime",       type text },
        { "CustomerID",      type text },
        { "CustomerName",    type text },
        { "City",            type text },
        { "Area",            type text },
        { "DriverID",        type text },
        { "DriverName",      type text },
        { "VehicleID",       type text },
        { "OrderValue",      type number },
        { "DeliveryFee",     type number },
        { "CODAmount",       type number },
        { "Status",          type text },
        { "DeliveryMinutes", Int64.Type },
        { "ServiceType",     type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [OrderID] <> null and [OrderID] <> "" )
in
    Rows


// =====================================================================
// 06. QUERY NAME: COD
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "COD", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "CODID",            type text },
        { "OrderID",          type text },
        { "Date",             type date },
        { "CustomerID",       type text },
        { "CustomerName",     type text },
        { "DriverID",         type text },
        { "DriverName",       type text },
        { "CODAmount",        type number },
        { "CollectedAmount",  type number },
        { "PendingAmount",    type number },
        { "SettlementStatus", type text },
        { "SettlementDate",   type date }
    }),
    Rows     = Table.SelectRows ( Typed, each [CODID] <> null and [CODID] <> "" )
in
    Rows


// =====================================================================
// 07. QUERY NAME: Revenue
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Revenue", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "RevenueID",    type text },
        { "Date",         type date },
        { "OrderID",      type text },
        { "CustomerID",   type text },
        { "CustomerName", type text },
        { "RevenueType",  type text },
        { "Amount",       type number },
        { "Status",       type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [RevenueID] <> null and [RevenueID] <> "" )
in
    Rows


// =====================================================================
// 08. QUERY NAME: Expenses
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Expenses", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "ExpenseID",     type text },
        { "Date",          type date },
        { "Category",      type text },
        { "Description",   type text },
        { "RelatedTo",     type text },
        { "City",          type text },
        { "Amount",        type number },
        { "Currency",      type text },
        { "PaymentStatus", type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [ExpenseID] <> null and [ExpenseID] <> "" )
in
    Rows


// =====================================================================
// 09. QUERY NAME: Fuel
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Fuel", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "FuelID",        type text },
        { "Date",          type date },
        { "VehicleID",     type text },
        { "VehicleType",   type text },
        { "DriverName",    type text },
        { "City",          type text },
        { "Liters",        type number },
        { "PricePerLiter", type number },
        { "FuelCost",      type number },
        { "OdometerKM",    type number }
    }),
    Rows     = Table.SelectRows ( Typed, each [FuelID] <> null and [FuelID] <> "" )
in
    Rows


// =====================================================================
// 10. QUERY NAME: Maintenance
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Maintenance", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "MaintenanceID",   type text },
        { "Date",            type date },
        { "VehicleID",       type text },
        { "VehicleType",     type text },
        { "DriverName",      type text },
        { "City",            type text },
        { "MaintenanceType", type text },
        { "Cost",            type number },
        { "Status",          type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [MaintenanceID] <> null and [MaintenanceID] <> "" )
in
    Rows


// =====================================================================
// 11. QUERY NAME: Invoices
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Invoices", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "InvoiceID",       type text },
        { "InvoiceMonth",    type date },
        { "CustomerID",      type text },
        { "CustomerName",    type text },
        { "City",            type text },
        { "DeliveredOrders", Int64.Type },
        { "InvoiceAmount",   type number },
        { "PaymentStatus",   type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [InvoiceID] <> null and [InvoiceID] <> "" )
in
    Rows


// =====================================================================
// 12. QUERY NAME: Driver_Settlements
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Driver_Settlements", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "SettlementID",    type text },
        { "Month",           type date },
        { "DriverID",        type text },
        { "DriverName",      type text },
        { "City",            type text },
        { "VehicleType",     type text },
        { "DeliveredOrders", Int64.Type },
        { "BaseSalary",      type number },
        { "Commission",      type number },
        { "GrossPay",        type number },
        { "PaymentStatus",   type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [SettlementID] <> null and [SettlementID] <> "" )
in
    Rows


// =====================================================================
// 13. QUERY NAME: Journal_Entries
// =====================================================================
let
    Source   = Excel.Workbook ( File.Contents ( ExcelPath ), null, true ),
    Sheet    = Source{[ Item = "Journal_Entries", Kind = "Sheet" ]}[Data],
    Headers  = Table.PromoteHeaders ( Sheet, [ PromoteAllScalars = true ] ),
    Typed    = Table.TransformColumnTypes ( Headers, {
        { "JournalID",   type text },
        { "Date",        type date },
        { "SourceID",    type text },
        { "AccountCode", type text },
        { "AccountName", type text },
        { "Debit",       type number },
        { "Credit",      type number },
        { "Description", type text }
    }),
    Rows     = Table.SelectRows ( Typed, each [JournalID] <> null and [JournalID] <> "" )
in
    Rows
