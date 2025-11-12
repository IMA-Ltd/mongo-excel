# MongoDB to Excel Export Tool

A Node.js application that efficiently exports MongoDB collections to Excel files with memory-optimized batch processing and automatic multi-tab organization.

## Features

- **Memory-Efficient Batch Processing**: Processes documents in configurable batches to handle large datasets
- **Multi-Tab Organization**: Automatically creates separate Excel tabs based on noun/modifier pairs
- **Automatic Tab Splitting**: When a tab exceeds 1 million records, new tabs are created automatically
- **Progress Logging**: Real-time progress updates and performance metrics
- **Summary Reporting**: Dedicated summary tab with counts and statistics
- **Date-Based File Naming**: Files named with YYYY-MM-DD_Timestamp format
- **Configurable Query**: Easy-to-modify collection name and query parameters

## Installation

1. Clone or download this project
2. Install dependencies:
   ```bash
   npm install
   ```

## Configuration

### Environment Variables

1. Copy the example environment file:

   ```bash
   copy .env.example .env
   ```

2. Edit `.env` with your MongoDB connection details:

   ```env
   # MongoDB Configuration
   MONGO_CONNECTION_STRING=mongodb://localhost:27017/your_database

   # Application Configuration
   COLLECTION_NAME=your_collection_name
   OUTPUT_DIRECTORY=./output
   BATCH_SIZE=1000
   MAX_RECORDS_PER_TAB=1000000
   ```

### Query Configuration

Edit the `QUERY` variable in `src/index.js` for custom filtering:

```javascript
const QUERY = {}; // Your query filter (e.g., { status: 'active' })
```

## Custom Data Transformation

Implement the `transformDocument()` function in `src/index.js` to map your MongoDB document fields to Excel columns:

```javascript
transformDocument(document) {
  return {
    noun: document.category?.name || 'Unknown',
    modifier: document.type?.modifier || 'Default',
    rowData: {
      id: document._id?.toString(),
      name: document.name,
      category: document.category?.name,
      // Add your fields here
    }
  };
}
```

## Usage

### Command Line

```bash
npm start
```

### VS Code Task

1. Press `Ctrl+Shift+P` (or `Cmd+Shift+P` on Mac)
2. Type "Tasks: Run Task"
3. Select "Run MongoDB Export"

### Development Mode (with auto-restart)

```bash
npm run dev
```

## Output

The tool generates:

- Excel file in the `output/` directory
- File named as `YYYY-MM-DD_HH-MM-SS.xlsx`
- Summary tab with record counts for each noun/modifier pair
- Individual tabs for each noun/modifier combination
- Overflow tabs (numbered) when record limits are exceeded

## Example Output Structure

```
📁 output/
  📄 2024-11-12_14-30-25.xlsx
    📊 Summary (Overview of all data)
    📝 Electronics_Premium
    📝 Electronics_Standard
    📝 Books_Hardcover
    📝 Books_Paperback_2 (overflow tab)
```

## Performance

- **Memory Usage**: Constant memory footprint regardless of dataset size
- **Processing Speed**: ~1000-5000 records per second (depends on document complexity)
- **Scalability**: Tested with millions of records

## Dependencies

- **mongodb**: MongoDB Node.js driver
- **exceljs**: Excel file creation and manipulation
- **Node.js**: Runtime environment

## Troubleshooting

### Connection Issues

- Verify MongoDB connection string
- Ensure MongoDB server is running
- Check firewall and network access

### Memory Issues

- Reduce `BATCH_SIZE` for large documents
- Increase Node.js memory limit: `node --max-old-space-size=4096 src/index.js`

### Performance Issues

- Optimize MongoDB query with indexes
- Adjust `BATCH_SIZE` based on your system
- Consider running during off-peak hours

## Development

The project structure:

```
📁 mongo-excel/
  📁 src/
    📄 index.js          # Main application
  📁 output/             # Generated Excel files
  📄 package.json       # Dependencies and scripts
  📄 README.md          # This file
```

## License

MIT License
