#!/usr/bin/env python3
"""
Financial Model Analyzer - A general-purpose tool for analyzing financial models
"""

import asyncio
import json
import os
import sys
from pathlib import Path
from typing import Dict, List, Optional, Any
import argparse
import logging
from functools import wraps

import pandas as pd
import openpyxl
from openai import AsyncOpenAI
from aiohttp import web, ClientSession
import aiofiles
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# Configuration
MODELS_DIR = Path("models")
MODELS_DIR.mkdir(exist_ok=True)
CURRENT_MODEL_FILE = MODELS_DIR / "current_model.xlsx"

class JSONValidationError(Exception):
    """Raised when JSON validation fails"""
    pass

def validate_json_response(max_retries: int = 3):
    """Decorator to validate and retry JSON responses from OpenAI"""
    def decorator(func):
        @wraps(func)
        async def wrapper(*args, **kwargs):
            for attempt in range(max_retries):
                try:
                    result = await func(*args, **kwargs)
                    if result == "NA":
                        return "NA"
                    
                    # Try to parse as JSON to validate
                    if isinstance(result, str):
                        json.loads(result)
                    
                    return result
                except (json.JSONDecodeError, JSONValidationError) as e:
                    logger.warning(f"JSON validation failed on attempt {attempt + 1}: {e}")
                    if attempt == max_retries - 1:
                        logger.error(f"Failed to get valid JSON after {max_retries} attempts")
                        return "NA"
                    continue
                except Exception as e:
                    logger.error(f"Unexpected error in {func.__name__}: {e}")
                    return "NA"
            return "NA"
        return wrapper
    return decorator

class FinancialModelAnalyzer:
    def __init__(self, api_key: Optional[str] = None):
        if api_key is None:
            api_key = os.getenv("OPENAI_API_KEY")
            if not api_key:
                raise ValueError(
                    "OpenAI API key not found. Please set OPENAI_API_KEY in your .env file or environment variables.\n"
                    "Copy env.example to .env and add your API key."
                )
        
        # Optional: Organization ID
        org_id = os.getenv("OPENAI_ORG_ID")
        
        self.client = AsyncOpenAI(
            api_key=api_key,
            organization=org_id if org_id else None
        )
        logger.info("Financial Model Analyzer initialized")

    def load_financial_model(self, file_path: str) -> Dict[str, pd.DataFrame]:
        """Load all sheets from Excel file"""
        logger.info(f"Loading financial model from: {file_path}")
        try:
            excel_file = pd.ExcelFile(file_path)
            sheets = {}
            for sheet_name in excel_file.sheet_names:
                df = pd.read_excel(file_path, sheet_name=sheet_name)
                
                # Convert datetime column names to strings
                df.columns = [str(col) for col in df.columns]
                
                # Convert datetime index to string if present
                if hasattr(df.index, 'strftime'):
                    df.index = df.index.strftime('%Y-%m-%d')
                
                sheets[sheet_name] = df
            logger.info(f"Successfully loaded {len(sheets)} sheets: {list(sheets.keys())}")
            return sheets
        except Exception as e:
            logger.error(f"Error loading financial model: {e}")
            raise

    def prepare_sheet_preview(self, sheets: Dict[str, pd.DataFrame], max_rows: int = 5, max_cols: int = 5) -> str:
        """Prepare sheet previews as CSV for initial analysis"""
        previews = []
        for sheet_name, df in sheets.items():
            # Get first max_rows and max_cols
            preview_df = df.iloc[:max_rows, :max_cols].copy()
            
            # Convert datetime columns to strings
            for col in preview_df.columns:
                if pd.api.types.is_datetime64_any_dtype(preview_df[col]):
                    preview_df[col] = preview_df[col].dt.strftime('%Y-%m-%d')
            
            # Convert any remaining datetime objects in the data
            for col in preview_df.columns:
                preview_df[col] = preview_df[col].apply(
                    lambda x: x.isoformat() if hasattr(x, 'isoformat') else str(x) if pd.isna(x) is False else ''
                )
            
            # Convert to CSV string
            csv_string = preview_df.to_csv(index=False)
            previews.append(f"Sheet: {sheet_name}\n{csv_string}")
        
        return "\n\n".join(previews)

    def prepare_detailed_sheets(self, sheets: Dict[str, pd.DataFrame], sheet_names: List[str], max_rows: int = 30, max_cols: int = 10) -> str:
        """Prepare detailed sheet data as JSON string"""
        detailed_data = {}
        for sheet_name in sheet_names:
            if sheet_name in sheets:
                df = sheets[sheet_name].copy()
                # Get first max_rows and max_cols
                subset_df = df.iloc[:max_rows, :max_cols]
                
                # Convert datetime columns to strings
                for col in subset_df.columns:
                    if pd.api.types.is_datetime64_any_dtype(subset_df[col]):
                        subset_df[col] = subset_df[col].dt.strftime('%Y-%m-%d')
                
                # Convert any remaining datetime objects in the data
                for col in subset_df.columns:
                    subset_df[col] = subset_df[col].apply(
                        lambda x: x.isoformat() if hasattr(x, 'isoformat') else str(x) if pd.isna(x) is False else None
                    )
                
                # Convert to JSON-serializable format
                detailed_data[sheet_name] = subset_df.fillna('').to_dict(orient="records")
        
        return json.dumps(detailed_data, indent=2, default=str)

    def prepare_final_sheet(self, sheets: Dict[str, pd.DataFrame], sheet_name: str, max_rows: int = 200, max_cols: int = 50) -> str:
        """
        Prepare final sheet data as JSON string
        
        Note: max_rows and max_cols directly affect token consumption and API costs.
        Higher values provide more context but consume more tokens.
        """
        if sheet_name not in sheets:
            return json.dumps({"error": f"Sheet '{sheet_name}' not found"})
        
        df = sheets[sheet_name].copy()
        # Get up to max_rows and max_cols
        final_df = df.iloc[:max_rows, :max_cols]
        
        # Convert datetime columns to strings
        for col in final_df.columns:
            if pd.api.types.is_datetime64_any_dtype(final_df[col]):
                final_df[col] = final_df[col].dt.strftime('%Y-%m-%d')
        
        # Convert any remaining datetime objects in the data
        for col in final_df.columns:
            final_df[col] = final_df[col].apply(
                lambda x: x.isoformat() if hasattr(x, 'isoformat') else str(x) if pd.isna(x) is False else None
            )
        
        # Convert to JSON-serializable format
        return json.dumps(final_df.fillna('').to_dict(orient="records"), indent=2, default=str)

    @validate_json_response(max_retries=3)
    async def identify_relevant_sheets(self, sheet_previews: str, user_query: str) -> str:
        """Stage 1: Identify relevant sheets based on user query"""
        logger.info("Stage 1: Identifying relevant sheets...")
        
        prompt = f"""
        You are a financial analyst. Given the following sheet previews from a financial model and a user query, identify which sheets are most relevant to answer the query.

        User Query: {user_query}

        Sheet Previews:
        {sheet_previews}

        Return a JSON array of sheet names (maximum 5 sheets) that are most relevant to the user's query. 
        Example format: ["Sheet1", "Sheet2", "Sheet3"]
        
        If no sheets seem relevant, return an empty array: []
        
        Return ONLY the JSON array, no other text.
        """

        try:
            response = await self.client.chat.completions.create(
                model="gpt-4.1-mini",
                messages=[
                    {"role": "system", "content": "You are a financial analyst assistant. Return only valid JSON."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.2
            )
            
            result = response.choices[0].message.content.strip()
            logger.info(f"Stage 1 result: {result}")
            return result
            
        except Exception as e:
            logger.error(f"Error in Stage 1: {e}")
            return "NA"

    @validate_json_response(max_retries=3)
    async def select_specific_sheet(self, detailed_sheets: str, sheet_names: List[str], user_query: str) -> str:
        """Stage 2: Select the most specific sheet for the query"""
        logger.info("Stage 2: Selecting specific sheet...")
        
        prompt = f"""
        You are a financial analyst. Given the following detailed sheet data from a financial model and a user query, select the ONE sheet that is most relevant to answer the query.

        User Query: {user_query}

        Available Sheets: {', '.join(sheet_names)}

        Detailed Sheet Data:
        {detailed_sheets}

        Return a JSON object with the sheet name:
        {{"sheet_name": "ExactSheetName"}}
        
        If no sheet is suitable, return: {{"sheet_name": "NA"}}
        
        Return ONLY the JSON object, no other text.
        """

        try:
            response = await self.client.chat.completions.create(
                model="gpt-4.1-mini",
                messages=[
                    {"role": "system", "content": "You are a financial analyst assistant. Return only valid JSON."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.2
            )
            
            result = response.choices[0].message.content.strip()
            logger.info(f"Stage 2 result: {result}")
            return result
            
        except Exception as e:
            logger.error(f"Error in Stage 2: {e}")
            return "NA"

    async def generate_final_analysis(self, sheet_data: str, user_query: str) -> str:
        """Stage 3: Generate final analysis based on the selected sheet"""
        logger.info("Stage 3: Generating final analysis...")
        
        # Get the data limits for context
        max_rows = int(os.getenv("MAX_ROWS", "200"))
        max_cols = int(os.getenv("MAX_COLS", "50"))
        
        prompt = f"""
        You are a financial analyst. Given the following sheet data from a financial model, answer the user's query as comprehensively as possible.

        User Query: {user_query}

        Sheet Data (limited to first {max_rows} rows and {max_cols} columns):
        {sheet_data}

        Note: The data provided is limited to the first {max_rows} rows and {max_cols} columns of the selected sheet. If your analysis suggests there might be more relevant data beyond these limits, mention this in your response.

        Provide a detailed analysis that directly answers the user's query. Include specific numbers, trends, and insights where relevant.
        Be concise but thorough in your response.
        """

        try:
            response = await self.client.chat.completions.create(
                model="gpt-4.1-mini",
                messages=[
                    {"role": "system", "content": "You are a financial analyst assistant providing detailed analysis."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.3
            )
            
            result = response.choices[0].message.content.strip()
            logger.info("Stage 3: Final analysis generated")
            return result
            
        except Exception as e:
            logger.error(f"Error in Stage 3: {e}")
            return "Unable to generate analysis due to technical error."

    async def analyze_query(self, user_query: str) -> str:
        """Main analysis pipeline"""
        if not CURRENT_MODEL_FILE.exists():
            return "No financial model loaded. Please upload a model first using: python main.py upload <file_path>"
        
        try:
            # Load the financial model
            sheets = self.load_financial_model(str(CURRENT_MODEL_FILE))
            
            # Stage 1: Identify relevant sheets
            sheet_previews = self.prepare_sheet_preview(sheets)
            relevant_sheets_json = await self.identify_relevant_sheets(sheet_previews, user_query)
            
            if relevant_sheets_json == "NA":
                return "Could not identify relevant sheets for your query."
            
            try:
                relevant_sheets = json.loads(relevant_sheets_json)
                if not relevant_sheets:
                    return "No relevant sheets found for your query."
                
                logger.info(f"Identified {len(relevant_sheets)} relevant sheets: {relevant_sheets}")
                
            except json.JSONDecodeError:
                return "Error processing sheet identification."
            
            # Stage 2: Select specific sheet
            detailed_sheets = self.prepare_detailed_sheets(sheets, relevant_sheets)
            selected_sheet_json = await self.select_specific_sheet(detailed_sheets, relevant_sheets, user_query)
            
            if selected_sheet_json == "NA":
                return "Could not select a specific sheet for your query."
            
            try:
                selected_sheet_data = json.loads(selected_sheet_json)
                selected_sheet = selected_sheet_data.get("sheet_name")
                
                if not selected_sheet or selected_sheet == "NA":
                    return "No suitable sheet found for your query."
                
                logger.info(f"Selected sheet: {selected_sheet}")
                
            except json.JSONDecodeError:
                return "Error processing sheet selection."
            
            # Stage 3: Generate final analysis
            # Get configurable max rows/cols from environment variables
            max_rows = int(os.getenv("MAX_ROWS", "200"))
            max_cols = int(os.getenv("MAX_COLS", "50"))
            
            logger.info(f"Preparing final sheet data with max {max_rows} rows and {max_cols} columns")
            final_sheet_data = self.prepare_final_sheet(sheets, selected_sheet, max_rows, max_cols)
            final_analysis = await self.generate_final_analysis(final_sheet_data, user_query)
            
            return final_analysis
            
        except Exception as e:
            logger.error(f"Error in analysis pipeline: {e}")
            return f"Error analyzing query: {str(e)}"

def upload_model(file_path: str) -> bool:
    """Upload a new financial model"""
    source_path = Path(file_path)
    if not source_path.exists():
        logger.error(f"File not found: {file_path}")
        return False
    
    if not source_path.suffix.lower() in ['.xlsx', '.xls']:
        logger.error(f"Invalid file type. Only Excel files (.xlsx, .xls) are supported.")
        return False
    
    try:
        # Copy file to models directory
        import shutil
        shutil.copy2(source_path, CURRENT_MODEL_FILE)
        logger.info(f"Successfully uploaded model: {file_path}")
        logger.info(f"Model saved as: {CURRENT_MODEL_FILE}")
        return True
    except Exception as e:
        logger.error(f"Error uploading model: {e}")
        return False

async def query_handler(request):
    """Handle query requests"""
    try:
        data = await request.json()
        user_query = data.get('query', '')
        
        if not user_query:
            return web.json_response({"error": "Query is required"}, status=400)
        
        analyzer = FinancialModelAnalyzer()
        result = await analyzer.analyze_query(user_query)
        
        return web.json_response({"result": result})
        
    except Exception as e:
        logger.error(f"Error in query handler: {e}")
        return web.json_response({"error": str(e)}, status=500)

async def upload_handler(request):
    """Handle file upload requests"""
    try:
        reader = await request.multipart()
        field = await reader.next()
        
        if field.name != 'file':
            return web.json_response({"error": "File field required"}, status=400)
        
        filename = field.filename
        if not filename.lower().endswith(('.xlsx', '.xls')):
            return web.json_response({"error": "Only Excel files are supported"}, status=400)
        
        # Save uploaded file
        async with aiofiles.open(CURRENT_MODEL_FILE, 'wb') as f:
            while True:
                chunk = await field.read_chunk()
                if not chunk:
                    break
                await f.write(chunk)
        
        logger.info(f"Successfully uploaded model: {filename}")
        return web.json_response({"message": "Model uploaded successfully"})
        
    except Exception as e:
        logger.error(f"Error in upload handler: {e}")
        return web.json_response({"error": str(e)}, status=500)

async def health_handler(request):
    """Health check endpoint"""
    model_loaded = CURRENT_MODEL_FILE.exists()
    return web.json_response({
        "status": "healthy",
        "model_loaded": model_loaded,
        "version": "1.0.0"
    })

def create_app():
    """Create aiohttp application"""
    app = web.Application()
    app.router.add_post('/query', query_handler)
    app.router.add_post('/upload', upload_handler)
    app.router.add_get('/health', health_handler)
    return app

async def main():
    """Main function"""
    parser = argparse.ArgumentParser(description='Financial Model Analyzer')
    parser.add_argument('command', choices=['upload', 'query', 'server'], help='Command to execute')
    parser.add_argument('arg', nargs='?', help='File path for upload or query string')
    parser.add_argument('--port', type=int, default=8080, help='Port for server mode')
    
    args = parser.parse_args()
    
    if args.command == 'upload':
        if not args.arg:
            print("Error: File path required for upload")
            sys.exit(1)
        
        success = upload_model(args.arg)
        if success:
            print("Model uploaded successfully!")
        else:
            print("Failed to upload model")
            sys.exit(1)
    
    elif args.command == 'query':
        if not args.arg:
            print("Error: Query string required")
            sys.exit(1)
        
        analyzer = FinancialModelAnalyzer()
        result = await analyzer.analyze_query(args.arg)
        print("\n" + "="*50)
        print("ANALYSIS RESULT")
        print("="*50)
        print(result)
        print("="*50)
    
    elif args.command == 'server':
        # Use environment variables for server configuration
        host = os.getenv("HOST", "localhost")
        port = int(os.getenv("PORT", str(args.port)))
        
        print(f"Starting server on {host}:{port}...")
        app = create_app()
        web.run_app(app, host=host, port=port)

if __name__ == "__main__":
    asyncio.run(main()) 