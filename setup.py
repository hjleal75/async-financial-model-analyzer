#!/usr/bin/env python3
"""
Setup script for Financial Model Analyzer
"""

import os
import sys
from pathlib import Path

def check_python_version():
    """Check if Python version is compatible"""
    if sys.version_info < (3, 8):
        print("Error: Python 3.8 or higher is required")
        sys.exit(1)
    print(f"✓ Python {sys.version_info.major}.{sys.version_info.minor} is compatible")

def install_dependencies():
    """Install required dependencies"""
    print("Installing dependencies...")
    os.system("pip install -r requirements.txt")
    print("✓ Dependencies installed")

def setup_env_file():
    """Setup .env file with OpenAI API key"""
    env_file = Path(".env")
    env_example = Path("env.example")
    
    if env_file.exists():
        print("✓ .env file already exists")
        return
    
    if os.getenv("OPENAI_API_KEY"):
        print("✓ OpenAI API key found in environment variables")
        return
    
    print("\nOpenAI API key setup:")
    print("1. Copy env.example to .env and add your API key")
    print("2. Or set environment variable: export OPENAI_API_KEY=your_key_here")
    
    choice = input("\nWould you like to create .env file now? (y/n): ").strip().lower()
    if choice == 'y':
        api_key = input("Enter your OpenAI API key: ").strip()
        if api_key:
            # Copy env.example to .env and replace the placeholder
            if env_example.exists():
                with open(env_example, 'r') as f:
                    content = f.read()
                
                # Replace the placeholder with actual API key
                content = content.replace("your_openai_api_key_here", api_key)
                
                with open(env_file, 'w') as f:
                    f.write(content)
                
                print("✓ .env file created with your API key")
            else:
                # Create basic .env file
                with open(env_file, 'w') as f:
                    f.write(f"OPENAI_API_KEY={api_key}\n")
                    f.write("# Data Processing Configuration\n")
                    f.write("# Higher values = more context but more tokens consumed (higher API costs)\n")
                    f.write("MAX_ROWS=200\n")
                    f.write("MAX_COLS=50\n")
                print("✓ .env file created with your API key")
        else:
            print("⚠ No API key provided")
    else:
        print("⚠ Remember to copy env.example to .env and add your OpenAI API key")

def create_directories():
    """Create necessary directories"""
    models_dir = Path("models")
    models_dir.mkdir(exist_ok=True)
    print("✓ Models directory created")

def main():
    """Main setup function"""
    print("Financial Model Analyzer Setup")
    print("=" * 40)
    
    check_python_version()
    install_dependencies()
    create_directories()
    setup_env_file()
    
    print("\n" + "=" * 40)
    print("Setup complete! 🎉")
    print("\nNext steps:")
    print("1. Make sure your .env file contains your OpenAI API key")
    print("2. Upload a financial model: python main.py upload model.xlsx")
    print("3. Query the model: python main.py query 'What are the revenue projections?'")
    print("4. Start server: python main.py server")
    print("5. Or use interactive mode: python client.py interactive")

if __name__ == "__main__":
    main() 