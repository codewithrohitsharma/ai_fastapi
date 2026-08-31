#!/usr/bin/env python
"""
Validation script to check if the environment is properly set up.
Usage: python validate_environment.py
"""

import sys
import importlib
import os
from pathlib import Path


def check_python_version():
    """Check Python version is 3.10+."""
    print("✓ Python Version Check")
    version = sys.version_info
    if version.major >= 3 and version.minor >= 10:
        print(f"  Python {version.major}.{version.minor}.{version.micro} ✓")
        return True
    else:
        print(f"  ✗ Python 3.10+ required, found {version.major}.{version.minor}")
        return False


def check_module(module_name, display_name=None):
    """Check if a module is installed."""
    display_name = display_name or module_name
    try:
        importlib.import_module(module_name)
        print(f"  {display_name} ✓")
        return True
    except ImportError:
        print(f"  ✗ {display_name} (install: pip install -r requirements.txt)")
        return False


def check_dependencies():
    """Check all required dependencies are installed."""
    print("\n✓ Dependency Check")
    
    dependencies = [
        ("fastapi", "FastAPI"),
        ("uvicorn", "Uvicorn"),
        ("pandas", "Pandas"),
        ("openpyxl", "OpenPyXL"),
        ("multipart", "python-multipart"),
        ("openai", "OpenAI"),
        ("dotenv", "python-dotenv"),
        ("fuzzywuzzy", "FuzzyWuzzy"),
    ]
    
    all_ok = True
    for module_name, display_name in dependencies:
        if not check_module(module_name, display_name):
            all_ok = False
    
    return all_ok


def check_files():
    """Check if required files exist."""
    print("\n✓ File Structure Check")
    
    files_to_check = [
        "main.py",
        "requirements.txt",
        "README.md",
        "docs/PRD.md",
    ]
    
    all_ok = True
    for file_path in files_to_check:
        full_path = Path(file_path)
        if full_path.exists():
            print(f"  {file_path} ✓")
        else:
            print(f"  ✗ {file_path} (missing)")
            all_ok = False
    
    return all_ok


def check_env_config():
    """Check environment configuration."""
    print("\n✓ Environment Configuration Check")
    
    env_file = Path(".env")
    if env_file.exists():
        print(f"  .env file found ✓")
        openai_key = os.getenv("OPENAI_API_KEY")
        if openai_key:
            print(f"  OPENAI_API_KEY set ✓")
        else:
            print(f"  OPENAI_API_KEY not set (optional - heuristics will be used)")
    else:
        print(f"  .env file not found (optional - heuristics will be used)")
    
    return True


def check_example_file():
    """Check for example files to test with."""
    print("\n✓ Example Files Check")
    
    example_files = [
        "Zwijger 21052026 CS en Arcoroc.xlsx",
    ]
    
    found = False
    for example_file in example_files:
        if Path(example_file).exists():
            print(f"  {example_file} ✓")
            found = True
    
    if not found:
        print(f"  No example files found (optional - needed only for testing)")
    
    return True


def main():
    """Run all validation checks."""
    print("=" * 60)
    print("Product Spreadsheet Mapper - Environment Validation")
    print("=" * 60)
    
    checks = [
        ("Python Version", check_python_version),
        ("Dependencies", check_dependencies),
        ("File Structure", check_files),
        ("Environment Config", check_env_config),
        ("Example Files", check_example_file),
    ]
    
    results = {}
    for check_name, check_func in checks:
        try:
            results[check_name] = check_func()
        except Exception as e:
            print(f"\n✗ Error during {check_name}: {e}")
            results[check_name] = False
    
    # Summary
    print("\n" + "=" * 60)
    print("Validation Summary")
    print("=" * 60)
    
    all_ok = True
    for check_name, result in results.items():
        status = "✓ PASS" if result else "✗ FAIL"
        print(f"{check_name}: {status}")
        if not result:
            all_ok = False
    
    print("=" * 60)
    
    if all_ok:
        print("\n✓ All checks passed! Ready to run the application.")
        print("\nNext steps:")
        print("  1. python main.py")
        print("  2. Visit http://localhost:8000/docs")
        print("  3. Run: python test_api.py")
        return 0
    else:
        print("\n✗ Some checks failed. Please resolve the issues above.")
        print("\nFor help, see: QUICKSTART.md")
        return 1


if __name__ == "__main__":
    sys.exit(main())
