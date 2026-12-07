
/**
 * NO WAHALA MANAGEMENT SYSTEM
 * Database Initialization
 */

const DATABASE_SHEETS = [
  {
    name: "Products",
    headers: [
      "ProductID",
      "SKU",
      "ProductName",
      "Category",
      "Brand",
      "CostPrice",
      "SellingPrice",
      "StockQuantity",
      "ReorderLevel",
      "Supplier",
      "Status",
      "CreatedAt",
      "UpdatedAt"
    ]
  },
  {
    name: "Sales",
    headers: [
      "SaleID",
      "SaleDate",
      "CustomerName",
      "PaymentMethod",
      "Subtotal",
      "Discount",
      "TotalAmount",
      "AmountPaid",
      "Balance",
      "RecordedBy",
      "Notes",
      "CreatedAt"
    ]
  },
  {
    name: "SaleItems",
    headers: [
      "SaleItemID",
      "SaleID",
      "ProductID",
      "ProductName",
      "Quantity",
      "UnitCost",
      "UnitPrice",
      "LineTotal",
      "LineProfit"
    ]
  },
  {
    name: "Expenses",
    headers: [
      "ExpenseID",
      "ExpenseDate",
      "Category",
      "Description",
      "Amount",
      "PaymentMethod",
      "RecordedBy",
      "Notes",
      "CreatedAt"
    ]
  },
  {
    name: "Categories",
    headers: [
      "CategoryID",
      "CategoryName",
      "Description",
      "Active"
    ]
  },
  {
    name: "Users",
    headers: [
      "UserID",
      "FullName",
      "Email",
      "Role",
      "Active",
      "CreatedAt"
    ]
  }
];


/**
 * Creates all required database worksheets.
 * Existing worksheets containing data are not overwritten.
 */

function initializeDatabase() {

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) {
    throw new Error("No active spreadsheet found.");
  }

  const createdSheets = [];
  const existingSheets = [];

  DATABASE_SHEETS.forEach((config) => {

    let sheet = spreadsheet.getSheetByName(config.name);

    if (!sheet) {
      sheet = spreadsheet.insertSheet(config.name);
    }

    // Do not overwrite existing records.
    if (sheet.getLastRow() > 0) {
      existingSheets.push(config.name);
      return;
    }

    // Insert column headings.
    const headerRange = sheet.getRange(
      1,
      1,
      1,
      config.headers.length
    );

    headerRange.setValues([config.headers]);

    // Format headings.
    headerRange
      .setBackground("#1F2937")
      .setFontColor("#FFFFFF")
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");

    // Improve worksheet appearance.
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 35);
    sheet.setColumnWidths(1, config.headers.length, 150);

    // Set worksheet tab colour.
    sheet.setTabColor("#2563EB");

    createdSheets.push(config.name);

  });

  SpreadsheetApp.flush();

  const result = {
    message: "Database initialization completed.",
    created: createdSheets,
    skipped: existingSheets
  };

  console.log(JSON.stringify(result, null, 2));

  return result;
}


/**
 * Serves the No Wahala web application.
 */
function doGet() {
  return HtmlService
    .createTemplateFromFile("Index")
    .evaluate()
    .setTitle("No Wahala Management System")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/**
 * Loads CSS and JavaScript partial files.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

