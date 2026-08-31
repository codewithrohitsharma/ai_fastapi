#!/usr/bin/env python
"""
Test script for the Product Spreadsheet Mapper API.
Usage: python test_api.py
"""

import requests
import sys
import os
from pathlib import Path


def test_health_check(base_url="http://localhost:8000"):
    """Test the health check endpoint."""
    print("\n=== Testing Health Check ===")
    try:
        response = requests.get(f"{base_url}/health")
        print(f"Status: {response.status_code}")
        print(f"Response: {response.json()}")
        return response.status_code == 200
    except Exception as e:
        print(f"Error: {e}")
        return False


def test_root_endpoint(base_url="http://localhost:8000"):
    """Test the root endpoint."""
    print("\n=== Testing Root Endpoint ===")
    try:
        response = requests.get(f"{base_url}/")
        print(f"Status: {response.status_code}")
        data = response.json()
        print(f"API Name: {data.get('name')}")
        print(f"Target Columns: {len(data.get('target_columns', []))} columns")
        return response.status_code == 200
    except Exception as e:
        print(f"Error: {e}")
        return False


def test_file_upload(file_path, base_url="http://localhost:8000"):
    """Test the file upload endpoint."""
    print(f"\n=== Testing File Upload ===")
    print(f"File: {file_path}")
    
    if not Path(file_path).exists():
        print(f"Error: File not found: {file_path}")
        return False
    
    try:
        with open(file_path, "rb") as f:
            files = {"file": f}
            response = requests.post(f"{base_url}/upload", files=files)
        
        print(f"Status: {response.status_code}")
        
        if response.status_code == 200:
            # Save the output file
            output_path = "test_output_products_mapped.xlsx"
            with open(output_path, "wb") as f:
                f.write(response.content)
            print(f"✓ Success! Output saved to: {output_path}")
            print(f"Output file size: {len(response.content)} bytes")
            return True
        else:
            print(f"Error: {response.text}")
            return False
    
    except Exception as e:
        print(f"Error: {e}")
        return False


def main():
    """Run all tests."""
    base_url = "http://localhost:8000"
    
    print("Product Spreadsheet Mapper - Test Suite")
    print("=" * 50)
    
    # Test health check
    health_ok = test_health_check(base_url)
    
    # Test root endpoint
    root_ok = test_root_endpoint(base_url)
    
    # Test file upload with example file
    test_file = "Zwijger 21052026 CS en Arcoroc.xlsx"
    upload_ok = False
    
    if Path(test_file).exists():
        upload_ok = test_file_upload(test_file, base_url)
    else:
        print(f"\nSkipping file upload test (file not found: {test_file})")
        print("To test, provide an Excel or CSV file in the current directory")
    
    # Summary
    print("\n" + "=" * 50)
    print("Test Summary:")
    print(f"  Health Check: {'✓ PASS' if health_ok else '✗ FAIL'}")
    print(f"  Root Endpoint: {'✓ PASS' if root_ok else '✗ FAIL'}")
    if Path(test_file).exists():
        print(f"  File Upload: {'✓ PASS' if upload_ok else '✗ FAIL'}")
    
    if health_ok and root_ok:
        print("\n✓ Basic tests passed!")
        return 0
    else:
        print("\n✗ Some tests failed")
        return 1


if __name__ == "__main__":
    sys.exit(main())
