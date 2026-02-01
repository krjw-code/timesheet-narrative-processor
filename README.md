# Timesheet Narrative Processor

AI-powered legal billing narrative enhancement with UTBMS classification.

## Features

- **Rich Narrative Transformation** - Transforms basic timesheet entries into detailed, professional narratives
- **UTBMS Classification** - Automatic work phase classification using Uniform Task-Based Management System codes
- **AI-Generated Executive Summary** - Business insights and analysis
- **Client-Specific Profiles** - Customizable billing guidelines per client
- **Value Articulation** - Highlights the value delivered to clients
- **Excel Export** - Formatted reports with enhanced narratives

## Tech Stack

- **Framework**: FastAPI
- **AI**: Azure OpenAI (GPT-4o)
- **Storage**: Azure Blob Storage
- **Processing**: pandas, openpyxl

## Setup

1. Clone the repository
2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
3. Copy `.env.example` to `.env` and configure your Azure credentials
4. Run the server:
   ```bash
   uvicorn app:app --reload
   ```

## Environment Variables

| Variable | Description |
|----------|-------------|
| `AZURE_STORAGE_CONNECTION_STRING` | Azure Blob Storage connection string |
| `AZURE_OPENAI_API_KEY` | Azure OpenAI API key |
| `AZURE_OPENAI_ENDPOINT` | Azure OpenAI endpoint URL |
| `AZURE_OPENAI_MODEL` | Model deployment name (default: gpt-4o) |

## API Endpoints

- `GET /` - Health check
- `GET /health` - Detailed health status
- `GET /clients` - List available client profiles
- `POST /process` - Submit timesheet for processing
- `GET /status/{job_id}` - Check job status

## Client Profiles

Pre-configured profiles for various clients:
- `default` - Standard UK Law Firm
- `shell_global` - Shell Global Legal
- `barclays_legal` - Barclays Legal Panel
- `government_gld` - Government Legal Department
- `hsbc` - HSBC Legal
- `bp_legal` - BP Legal

## License

MIT
