# MongoDB to Excel Export Project

This project exports data from MongoDB collections to Excel files with memory-efficient batch processing.

## Key Features

- Batch processing for memory efficiency
- Multi-tab Excel files based on noun/modifier pairs
- Automatic tab splitting for files exceeding 1M records
- Progress logging and summary reporting
- Date-based file naming

## Configuration

- Collection name and query are configurable at the top of the main file
- Transform function stub provided for custom field mapping
- Output directory configurable

## Dependencies

- mongodb: MongoDB driver
- ExcelJS: Excel file generation
- Node.js environment
