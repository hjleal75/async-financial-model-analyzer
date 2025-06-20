# Financial Model Analyzer

A general-purpose financial model analyzer that uses AI to extract insights from Excel-based financial models through natural language queries.

## Features

- **Multi-stage AI Analysis**: Uses a 3-stage pipeline to identify relevant sheets, select specific data, and generate comprehensive analysis
- **Command Line Interface**: Upload models and query them directly from the command line
- **Web API**: RESTful API for programmatic access
- **Natural Language Queries**: Ask questions about your financial model in plain English
- **Robust Error Handling**: Automatic retry with JSON validation and graceful fallback to 'NA' responses

## Installation

### Quick Setup (Recommended)
1. Clone the repository:
```bash
git clone <repository-url>
cd financial-model-analyzer
```

2. Run the setup script:
```bash
python setup.py
```

This will automatically install dependencies, create necessary directories, and help you configure your OpenAI API key.

### Manual Setup
1. Install dependencies:
```bash
pip install -r requirements.txt
```

2. Set up environment variables:
```bash
# Copy the example environment file
cp env.example .env

# Edit .env file and add your OpenAI API key
# OPENAI_API_KEY=your_openai_api_key_here
```

3. Create models directory:
```bash
mkdir models
```

## Usage

### Command Line Interface

#### Upload a Financial Model
```bash
python main.py upload /path/to/your/model.xlsx
```

#### Query the Model
```bash
python main.py query "What are the revenue projections for the next 5 years?"
```

#### Start Web Server
```bash
python main.py server --port 8080
```

### Interactive Client

For easier interaction, use the provided client script:

#### Interactive Mode
```bash
python client.py interactive
```

#### Upload via Client
```bash
python client.py upload /path/to/model.xlsx
```

#### Query via Client
```bash
python client.py query "What are the revenue projections?"
```

### Web API

#### Upload a Model
```bash
curl -X POST -F "file=@model.xlsx" http://localhost:8080/upload
```

#### Query the Model
```bash
curl -X POST -H "Content-Type: application/json" \
  -d '{"query": "What are the main cost drivers in this model?"}' \
  http://localhost:8080/query
```

#### Health Check
```bash
curl http://localhost:8080/health
```

## How It Works

The analyzer uses a sophisticated 3-stage AI pipeline:

### Stage 1: Sheet Identification
- Analyzes sheet names and first 5 rows (up to 5 columns) of each sheet
- Identifies up to 5 sheets most relevant to the user's query
- Returns sheet names in JSON format

### Stage 2: Sheet Selection
- Examines first 30 rows (up to 10 columns) of identified sheets
- Selects the single most relevant sheet for the specific query
- Returns selected sheet name in JSON format

### Stage 3: Final Analysis
- Processes up to 200 rows and 50 columns of the selected sheet
- Generates comprehensive analysis answering the user's query
- Returns detailed natural language response

## Configuration

The application uses environment variables for configuration. Copy `env.example` to `.env` and customize:

| Variable | Description | Required | Default |
|----------|-------------|----------|---------|
| `OPENAI_API_KEY` | Your OpenAI API key | Yes | - |
| `OPENAI_ORG_ID` | OpenAI Organization ID | No | - |
| `HOST` | Server host address | No | localhost |
| `PORT` | Server port | No | 8080 |
| `MAX_ROWS` | Maximum rows sent to OpenAI for final analysis | No | 200 |
| `MAX_COLS` | Maximum columns sent to OpenAI for final analysis | No | 50 |

**Note**: `MAX_ROWS` and `MAX_COLS` directly affect token consumption and API costs. Higher values provide more context but consume more tokens.

### Cost Optimization

To optimize API costs, you can adjust the data processing limits:

- **Small models (< 100 rows)**: Use default values (200 rows, 50 columns)
- **Large models (> 1000 rows)**: Consider reducing to 100 rows, 25 columns
- **Cost-sensitive usage**: Start with 50 rows, 20 columns and increase if needed

Monitor your OpenAI API usage dashboard to track token consumption.

## Architecture

- **Framework**: asyncio with aiohttp for high-performance async operations
- **AI Model**: GPT-4o-mini for cost-effective and accurate analysis
- **Data Processing**: pandas and openpyxl for Excel file handling
- **Error Handling**: Custom decorators with automatic retry and JSON validation
- **Storage**: Single model approach - uploaded models replace existing ones
- **Configuration**: Environment variables via .env file

## File Structure

```
financial-model-analyzer/
├── main.py              # Main application file
├── client.py            # Interactive client for easier usage
├── setup.py             # Setup script for easy installation
├── requirements.txt     # Python dependencies
├── README.md           # This file
├── env.example         # Example environment file
├── .env                # Environment variables (create from env.example)
├── models/             # Directory for uploaded models
│   └── current_model.xlsx  # Current active model
└── .gitignore          # Git ignore file (excludes .env)
```

## Error Handling

The application includes robust error handling:

- **JSON Validation**: Automatic validation of AI responses with retry logic
- **File Validation**: Checks for valid Excel files before processing
- **Graceful Fallbacks**: Returns 'NA' when AI cannot process requests
- **Comprehensive Logging**: Detailed logging without spam

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests if applicable
5. Submit a pull request

## License

This project is open source and available under the MIT License.

## Support

For issues and questions:
1. Check the logs for detailed error messages
2. Ensure your `.env` file contains a valid OpenAI API key
3. Verify your Excel file is not corrupted
4. Check that the file contains actual financial data

## Example Queries

- "What are the revenue projections for the next 5 years?"
- "What are the main cost drivers in this model?"
- "How does EBITDA trend over time?"
- "What assumptions are built into the cash flow model?"
- "What are the key financial metrics and ratios?"
- "How sensitive is the model to changes in pricing?" 