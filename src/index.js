require("dotenv").config();
const { MongoClient } = require("mongodb");
const ExcelJS = require("exceljs");
const fs = require("fs").promises;
const path = require("path");

// ============== CONFIGURATION VARIABLES ==============
// Update these variables in the .env file or modify here as needed
const COLLECTION_NAME = process.env.COLLECTION_NAME || "your_collection_name";
const MONGO_CONNECTION_STRING = process.env.MONGO_CONNECTION_STRING || "mongodb://localhost:27017/your_database";
const QUERY = {}; // Update this with your specific query, e.g., { status: 'active', createdAt: { $gte: new Date('2024-01-01') } }
const OUTPUT_DIRECTORY = process.env.OUTPUT_DIRECTORY || "./output";
const BATCH_SIZE = parseInt(process.env.BATCH_SIZE) || 1000; // Number of documents to process at once
const MAX_RECORDS_PER_TAB = parseInt(process.env.MAX_RECORDS_PER_TAB) || 1000000; // 1 million records per tab
// =====================================================

class MongoToExcelExporter {
  constructor() {
    this.client = null;
    this.workbook = null;
    this.worksheets = new Map(); // Track worksheets by noun-modifier key
    this.recordCounts = new Map(); // Track record counts by noun-modifier
    this.tabCounters = new Map(); // Track tab numbers for overflow tabs
    this.filename = this.generateFilename();
  }

  generateFilename() {
    const now = new Date();
    const dateStr = now.toISOString().split("T")[0]; // YYYY-MM-DD
    const timestamp = now.toISOString().replace(/[:.]/g, "-").replace("T", "_").split(".")[0];
    return `${dateStr}_${timestamp}.xlsx`;
  }

  async connect() {
    try {
      console.log("Connecting to MongoDB...");
      this.client = new MongoClient(MONGO_CONNECTION_STRING);
      await this.client.connect();
      console.log("Connected to MongoDB successfully");
    } catch (error) {
      console.error("Failed to connect to MongoDB:", error);
      throw error;
    }
  }

  async initializeWorkbook() {
    this.workbook = new ExcelJS.Workbook();
    this.workbook.creator = "MongoDB Excel Exporter";
    this.workbook.created = new Date();

    // Ensure output directory exists
    await fs.mkdir(OUTPUT_DIRECTORY, { recursive: true });
    console.log(`Initialized workbook: ${this.filename}`);
  }

  /**
   * Transform function to map MongoDB document to Excel row
   * CUSTOMIZE THIS FUNCTION based on your document structure
   * @param {Object} document - MongoDB document
   * @returns {Object} - Object with noun, modifier, and row data
   */
  transformDocument(document) {
    // TODO: Implement your custom transformation logic here
    // This is a stub - replace with your actual field mapping

    // Example transformation:
    return {
      noun: document.category?.name || "Unknown",
      modifier: document.type?.modifier || "Default",
      rowData: {
        id: document._id?.toString(),
        name: document.name,
        category: document.category?.name,
        modifier: document.type?.modifier,
        createdAt: document.createdAt,
        status: document.status,
        // Add more fields as needed
      },
    };
  }

  getWorksheetKey(noun, modifier, tabNumber = 1) {
    return `${noun}_${modifier}_${tabNumber}`;
  }

  getTabName(noun, modifier, tabNumber = 1) {
    const baseName = `${noun}_${modifier}`;
    return tabNumber > 1 ? `${baseName}_${tabNumber}` : baseName;
  }

  async getOrCreateWorksheet(noun, modifier) {
    const counterKey = `${noun}_${modifier}`;

    // Get current tab number for this noun-modifier pair
    let currentTabNumber = this.tabCounters.get(counterKey) || 1;
    let worksheetKey = this.getWorksheetKey(noun, modifier, currentTabNumber);

    // Check if current worksheet exists and is under the record limit
    let worksheet = this.worksheets.get(worksheetKey);
    if (worksheet && worksheet.rowCount <= MAX_RECORDS_PER_TAB) {
      return worksheet;
    }

    // Create new worksheet or overflow to next tab
    if (worksheet && worksheet.rowCount > MAX_RECORDS_PER_TAB) {
      currentTabNumber++;
      this.tabCounters.set(counterKey, currentTabNumber);
      worksheetKey = this.getWorksheetKey(noun, modifier, currentTabNumber);
      console.log(`Creating overflow tab ${currentTabNumber} for ${noun}_${modifier}`);
    }

    const tabName = this.getTabName(noun, modifier, currentTabNumber);
    worksheet = this.workbook.addWorksheet(tabName);

    // Set up headers (customize based on your data structure)
    worksheet.columns = [
      { header: "ID", key: "id", width: 20 },
      { header: "Name", key: "name", width: 30 },
      { header: "Category", key: "category", width: 20 },
      { header: "Modifier", key: "modifier", width: 15 },
      { header: "Created At", key: "createdAt", width: 20 },
      { header: "Status", key: "status", width: 15 },
      // Add more columns as needed
    ];

    this.worksheets.set(worksheetKey, worksheet);
    return worksheet;
  }

  async processDocuments() {
    const db = this.client.db();
    const collection = db.collection(COLLECTION_NAME);

    console.log(`Starting export from collection: ${COLLECTION_NAME}`);
    console.log(`Query:`, JSON.stringify(QUERY, null, 2));

    const totalCount = await collection.countDocuments(QUERY);
    console.log(`Total documents to process: ${totalCount}`);

    let processedCount = 0;
    const cursor = collection.find(QUERY).batchSize(BATCH_SIZE);

    const batch = [];

    for await (const document of cursor) {
      batch.push(document);

      if (batch.length >= BATCH_SIZE) {
        await this.processBatch(batch);
        processedCount += batch.length;
        console.log(`Processed ${processedCount}/${totalCount} documents (${((processedCount / totalCount) * 100).toFixed(1)}%)`);
        batch.length = 0; // Clear the batch
      }
    }

    // Process remaining documents
    if (batch.length > 0) {
      await this.processBatch(batch);
      processedCount += batch.length;
    }

    console.log(`Completed processing ${processedCount} documents`);
    return processedCount;
  }

  async processBatch(documents) {
    for (const document of documents) {
      try {
        const { noun, modifier, rowData } = this.transformDocument(document);
        const worksheet = await this.getOrCreateWorksheet(noun, modifier);

        // Add row to worksheet
        worksheet.addRow(rowData);

        // Update counters
        const counterKey = `${noun}_${modifier}`;
        this.recordCounts.set(counterKey, (this.recordCounts.get(counterKey) || 0) + 1);
      } catch (error) {
        console.error("Error processing document:", document._id, error);
      }
    }
  }

  async createSummaryWorksheet() {
    console.log("Creating summary worksheet...");
    const summarySheet = this.workbook.addWorksheet("Summary", { state: "visible" });

    // Move summary sheet to the beginning
    this.workbook.worksheets.splice(0, 0, this.workbook.worksheets.pop());

    summarySheet.columns = [
      { header: "Noun", key: "noun", width: 25 },
      { header: "Modifier", key: "modifier", width: 25 },
      { header: "Record Count", key: "count", width: 15 },
      { header: "Number of Tabs", key: "tabs", width: 15 },
    ];

    // Add summary data
    for (const [key, count] of this.recordCounts.entries()) {
      const [noun, modifier] = key.split("_");
      const tabCount = this.tabCounters.get(key) || 1;

      summarySheet.addRow({
        noun,
        modifier,
        count,
        tabs: tabCount,
      });

      console.log(`${noun}_${modifier}: ${count} records across ${tabCount} tab(s)`);
    }

    // Add total row
    const totalRecords = Array.from(this.recordCounts.values()).reduce((sum, count) => sum + count, 0);
    summarySheet.addRow({
      noun: "TOTAL",
      modifier: "",
      count: totalRecords,
      tabs: this.workbook.worksheets.length - 1, // Exclude summary sheet
    });

    // Style the header row
    const headerRow = summarySheet.getRow(1);
    headerRow.font = { bold: true };
    headerRow.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFE0E0E0" },
    };
  }

  async saveWorkbook() {
    const filepath = path.join(OUTPUT_DIRECTORY, this.filename);
    console.log(`Saving workbook to: ${filepath}`);

    await this.workbook.xlsx.writeFile(filepath);
    console.log("Workbook saved successfully");
    return filepath;
  }

  async disconnect() {
    if (this.client) {
      await this.client.close();
      console.log("Disconnected from MongoDB");
    }
  }

  async export() {
    const startTime = Date.now();

    try {
      await this.connect();
      await this.initializeWorkbook();

      const processedCount = await this.processDocuments();

      if (processedCount > 0) {
        await this.createSummaryWorksheet();
        const filepath = await this.saveWorkbook();

        const duration = (Date.now() - startTime) / 1000;
        console.log(`\n=== Export Complete ===`);
        console.log(`File: ${filepath}`);
        console.log(`Total records: ${processedCount}`);
        console.log(`Total tabs: ${this.workbook.worksheets.length}`);
        console.log(`Duration: ${duration.toFixed(2)} seconds`);
        console.log(`Records per second: ${(processedCount / duration).toFixed(2)}`);

        return { filepath, recordCount: processedCount, duration };
      } else {
        console.log("No documents found matching the query");
        return null;
      }
    } catch (error) {
      console.error("Export failed:", error);
      throw error;
    } finally {
      await this.disconnect();
    }
  }
}

// Main execution
async function main() {
  console.log("MongoDB to Excel Export Tool");
  console.log("============================");

  const exporter = new MongoToExcelExporter();

  try {
    await exporter.export();
  } catch (error) {
    console.error("Export process failed:", error);
    process.exit(1);
  }
}

// Run the export if this file is executed directly
if (require.main === module) {
  main();
}

module.exports = MongoToExcelExporter;
