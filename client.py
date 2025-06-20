#!/usr/bin/env python3
"""
Simple client for the Financial Model Analyzer
"""

import asyncio
import aiohttp
import json
import sys
from pathlib import Path

class FinancialModelClient:
    def __init__(self, base_url: str = "http://localhost:8080"):
        self.base_url = base_url
    
    async def upload_model(self, file_path: str) -> bool:
        """Upload a financial model to the analyzer"""
        file_path = Path(file_path)
        if not file_path.exists():
            print(f"Error: File not found: {file_path}")
            return False
        
        async with aiohttp.ClientSession() as session:
            try:
                with open(file_path, 'rb') as f:
                    data = aiohttp.FormData()
                    data.add_field('file', f, filename=file_path.name)
                    
                    async with session.post(f"{self.base_url}/upload", data=data) as response:
                        if response.status == 200:
                            result = await response.json()
                            print(f"Success: {result['message']}")
                            return True
                        else:
                            error = await response.json()
                            print(f"Error: {error.get('error', 'Unknown error')}")
                            return False
            except Exception as e:
                print(f"Error uploading file: {e}")
                return False
    
    async def query_model(self, query: str) -> str:
        """Query the financial model"""
        async with aiohttp.ClientSession() as session:
            try:
                payload = {"query": query}
                async with session.post(f"{self.base_url}/query", json=payload) as response:
                    if response.status == 200:
                        result = await response.json()
                        return result['result']
                    else:
                        error = await response.json()
                        return f"Error: {error.get('error', 'Unknown error')}"
            except Exception as e:
                return f"Error querying model: {e}"

async def main():
    """Main function for the client"""
    if len(sys.argv) < 2:
        print("Usage:")
        print("  python client.py upload <file_path>")
        print("  python client.py query '<query_string>'")
        print("  python client.py interactive")
        return
    
    client = FinancialModelClient()
    command = sys.argv[1]
    
    if command == "upload":
        if len(sys.argv) < 3:
            print("Error: File path required for upload")
            return
        
        file_path = sys.argv[2]
        success = await client.upload_model(file_path)
        if success:
            print("Model uploaded successfully! You can now query it.")
        
    elif command == "query":
        if len(sys.argv) < 3:
            print("Error: Query string required")
            return
        
        query = sys.argv[2]
        print(f"Querying: {query}")
        print("-" * 50)
        
        result = await client.query_model(query)
        print(result)
        print("-" * 50)
    
    elif command == "interactive":
        print("Financial Model Analyzer - Interactive Mode")
        print("Type 'exit' to quit, 'upload <file>' to upload a model")
        print("-" * 50)
        
        while True:
            try:
                user_input = input("\n> ").strip()
                
                if user_input.lower() == 'exit':
                    print("Goodbye!")
                    break
                
                if user_input.startswith('upload '):
                    file_path = user_input[7:].strip()
                    await client.upload_model(file_path)
                    continue
                
                if not user_input:
                    continue
                
                print(f"Analyzing: {user_input}")
                print("-" * 30)
                
                result = await client.query_model(user_input)
                print(result)
                print("-" * 30)
                
            except KeyboardInterrupt:
                print("\nGoodbye!")
                break
            except EOFError:
                print("\nGoodbye!")
                break
    
    else:
        print(f"Unknown command: {command}")
        print("Available commands: upload, query, interactive")

if __name__ == "__main__":
    asyncio.run(main()) 