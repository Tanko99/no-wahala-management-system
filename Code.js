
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


/**
 * NO WAHALA - INVENTORY MANAGEMENT
 * Backend functions for products and categories.
 */


/**
 * Returns a worksheet or throws an error if it does not exist.
 */
function getDatabaseSheet_(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    throw new Error("Database worksheet not found: " + sheetName);
  }

  return sheet;
}


/**
 * Converts worksheet headers into column positions.
 */
function getHeaderMap_(sheet) {
  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0];

  const map = {};

  headers.forEach((header, index) => {
    map[String(header).trim()] = index;
  });

  return map;
}


/**
 * Converts dates into strings suitable for the browser.
 */
function serializeDate_(value) {
  if (value instanceof Date) {
    return value.toISOString();
  }

  return value || "";
}


/**
 * Generates a descriptive SKU prefix.
 * Example: Samsung Charger -> SAM-CHA
 */
function getSKUPrefix_(brand, productName) {
  function clean(value) {
    return String(value || "")
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, "");
  }

  const brandCode = clean(brand).substring(0, 3) || "GEN";
  const nameCode = clean(productName).substring(0, 3) || "PRD";

  return brandCode + "-" + nameCode;
}


/**
 * Generates a unique SKU using brand and product name.
 */
function generateSKU(brand, productName) {
  const prefix = getSKUPrefix_(brand, productName);
  const sheet = getDatabaseSheet_("Products");
  const headerMap = getHeaderMap_(sheet);

  const skuColumn = headerMap.SKU + 1;
  const lastRow = sheet.getLastRow();

  let highestNumber = 0;

  if (lastRow >= 2) {
    const existingSKUs = sheet
      .getRange(2, skuColumn, lastRow - 1, 1)
      .getValues()
      .flat();

    existingSKUs.forEach(sku => {
      const match = String(sku).match(
        new RegExp("^" + prefix + "-(\\d+)$")
      );

      if (match) {
        highestNumber = Math.max(
          highestNumber,
          Number(match[1])
        );
      }
    });
  }

  return prefix + "-" +
    String(highestNumber + 1).padStart(3, "0");
}


/**
 * Retrieves all products from the Products worksheet.
 */
function getProducts() {
  const sheet = getDatabaseSheet_("Products");
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const headerMap = getHeaderMap_(sheet);

  const rows = sheet
    .getRange(2, 1, lastRow - 1, sheet.getLastColumn())
    .getValues();

  return rows.map(row => ({
    productID: row[headerMap.ProductID],
    sku: row[headerMap.SKU],
    productName: row[headerMap.ProductName],
    category: row[headerMap.Category],
    brand: row[headerMap.Brand],
    costPrice: Number(row[headerMap.CostPrice]) || 0,
    sellingPrice: Number(row[headerMap.SellingPrice]) || 0,
    stockQuantity: Number(row[headerMap.StockQuantity]) || 0,
    reorderLevel: Number(row[headerMap.ReorderLevel]) || 0,
    supplier: row[headerMap.Supplier],
    status: row[headerMap.Status],
    createdAt: serializeDate_(row[headerMap.CreatedAt]),
    updatedAt: serializeDate_(row[headerMap.UpdatedAt])
  }));
}


/**
 * Adds a new product to the Products worksheet.
 */
function addProduct(product) {
  if (!product || typeof product !== "object") {
    throw new Error("Invalid product information.");
  }

  const productName = String(product.productName || "").trim();
  const brand = String(product.brand || "").trim();
  const category = String(product.category || "").trim();
  const supplier = String(product.supplier || "").trim();

  if (!productName || !category || !brand) {
    throw new Error("Product name, brand and category are required.");
  }

  const costPrice = Number(product.costPrice);
  const sellingPrice = Number(product.sellingPrice);
  const stockQuantity = Number(product.stockQuantity);
  const reorderLevel = Number(product.reorderLevel);

  if (
    !Number.isFinite(costPrice) || costPrice < 0 ||
    !Number.isFinite(sellingPrice) || sellingPrice < 0
  ) {
    throw new Error("Enter valid non-negative product prices.");
  }

  if (
    !Number.isInteger(stockQuantity) || stockQuantity < 0 ||
    !Number.isInteger(reorderLevel) || reorderLevel < 0
  ) {
    throw new Error("Stock quantity and reorder level must be non-negative whole numbers.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const categorySheet = getDatabaseSheet_("Categories");
    const categoryMap = getHeaderMap_(categorySheet);
    const categoryLastRow = categorySheet.getLastRow();

    let categoryExists = false;

    if (categoryLastRow >= 2) {
      const categoryRows = categorySheet
        .getRange(2, 1, categoryLastRow - 1, categorySheet.getLastColumn())
        .getValues();

      categoryExists = categoryRows.some(row =>
        String(row[categoryMap.CategoryName]).trim().toLowerCase() ===
          category.toLowerCase() &&
        String(row[categoryMap.Active]).toLowerCase() !== "false"
      );
    }

    if (!categoryExists) {
      throw new Error("This category does not exist or is inactive. Create or activate it first.");
    }

    const sheet = getDatabaseSheet_("Products");
    const headerMap = getHeaderMap_(sheet);

    const sku = generateSKU(brand, productName);

    const productID = "PRD-" +
      Utilities.getUuid().replace(/-/g, "").substring(0, 12).toUpperCase();

    const now = new Date();

    const newRow = [];

    newRow[headerMap.ProductID] = productID;
    newRow[headerMap.SKU] = sku;
    newRow[headerMap.ProductName] = productName;
    newRow[headerMap.Category] = category;
    newRow[headerMap.Brand] = brand;
    newRow[headerMap.CostPrice] = costPrice;
    newRow[headerMap.SellingPrice] = sellingPrice;
    newRow[headerMap.StockQuantity] = stockQuantity;
    newRow[headerMap.ReorderLevel] = reorderLevel;
    newRow[headerMap.Supplier] = supplier;
    newRow[headerMap.Status] = "Active";
    newRow[headerMap.CreatedAt] = now;
    newRow[headerMap.UpdatedAt] = now;

    const completeRow = Array(sheet.getLastColumn()).fill("");

    Object.keys(newRow).forEach(index => {
      completeRow[Number(index)] = newRow[index];
    });

    sheet.appendRow(completeRow);

    return {
      success: true,
      message: "Product added successfully.",
      productID: productID,
      sku: sku
    };

  } finally {
    lock.releaseLock();
  }
}


/**
 * Updates an existing product using its ProductID.
 * Only supplied fields are updated.
 */
function updateProduct(productID, updates) {
  if (!productID || !updates || typeof updates !== "object") {
    throw new Error("Product ID and update information are required.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getDatabaseSheet_("Products");
    const headerMap = getHeaderMap_(sheet);
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      throw new Error("No products are registered.");
    }

    const idColumn = headerMap.ProductID + 1;

    const ids = sheet
      .getRange(2, idColumn, lastRow - 1, 1)
      .getValues();

    const index = ids.findIndex(row =>
      String(row[0]) === String(productID)
    );

    if (index === -1) {
      throw new Error("Product not found.");
    }

    const rowNumber = index + 2;
    const editableFields = [
      "ProductName",
      "Category",
      "Brand",
      "CostPrice",
      "SellingPrice",
      "StockQuantity",
      "ReorderLevel",
      "Supplier",
      "Status"
    ];

    const currentRow = sheet
      .getRange(rowNumber, 1, 1, sheet.getLastColumn())
      .getValues()[0];

    editableFields.forEach(field => {
      if (!Object.prototype.hasOwnProperty.call(updates, field)) {
        return;
      }

      const value = updates[field];

      if (["CostPrice", "SellingPrice", "StockQuantity", "ReorderLevel"].includes(field)) {
        const number = Number(value);

        if (!Number.isFinite(number) || number < 0) {
          throw new Error("Invalid value for " + field);
        }

        if (
          ["StockQuantity", "ReorderLevel"].includes(field) &&
          !Number.isInteger(number)
        ) {
          throw new Error(field + " must be a whole number.");
        }

        currentRow[headerMap[field]] = number;
      } else {
        currentRow[headerMap[field]] = String(value).trim();
      }
    });

    if (
      Object.prototype.hasOwnProperty.call(updates, "ProductName") &&
      !String(currentRow[headerMap.ProductName]).trim()
    ) {
      throw new Error("Product name cannot be empty.");
    }

    if (
      Object.prototype.hasOwnProperty.call(updates, "Category")
    ) {
      const category = String(currentRow[headerMap.Category]).trim();
      const categories = getCategories();

      if (!categories.some(item =>
        item.active &&
        item.categoryName.toLowerCase() === category.toLowerCase()
      )) {
        throw new Error("Select an existing active category.");
      }
    }

    currentRow[headerMap.UpdatedAt] = new Date();

    sheet
      .getRange(rowNumber, 1, 1, currentRow.length)
      .setValues([currentRow]);

    return {
      success: true,
      message: "Product updated successfully."
    };

  } finally {
    lock.releaseLock();
  }
}


/**
 * Retrieves all categories.
 */
function getCategories() {
  const sheet = getDatabaseSheet_("Categories");
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const headerMap = getHeaderMap_(sheet);

  return sheet
    .getRange(2, 1, lastRow - 1, sheet.getLastColumn())
    .getValues()
    .map(row => ({
      categoryID: row[headerMap.CategoryID],
      categoryName: String(row[headerMap.CategoryName] || ""),
      description: row[headerMap.Description] || "",
      active: String(row[headerMap.Active]).toLowerCase() !== "false"
    }));
}


/**
 * Creates a new category.
 */
function addCategory(categoryName, description) {
  categoryName = String(categoryName || "").trim();
  description = String(description || "").trim();

  if (!categoryName) {
    throw new Error("Category name is required.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getDatabaseSheet_("Categories");
    const headerMap = getHeaderMap_(sheet);
    const lastRow = sheet.getLastRow();

    if (lastRow >= 2) {
      const existingNames = sheet
        .getRange(2, headerMap.CategoryName + 1, lastRow - 1, 1)
        .getValues()
        .flat();

      const duplicate = existingNames.some(name =>
        String(name).trim().toLowerCase() === categoryName.toLowerCase()
      );

      if (duplicate) {
        throw new Error("This category already exists.");
      }
    }

    const newRow = Array(sheet.getLastColumn()).fill("");

    newRow[headerMap.CategoryID] =
      "CAT-" + Utilities.getUuid().replace(/-/g, "").substring(0, 12).toUpperCase();

    newRow[headerMap.CategoryName] = categoryName;
    newRow[headerMap.Description] = description;
    newRow[headerMap.Active] = true;

    sheet.appendRow(newRow);

    return {
      success: true,
      message: "Category created successfully."
    };

  } finally {
    lock.releaseLock();
  }
}

