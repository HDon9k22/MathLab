#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Test backend connectivity and exam content loading"""

from pathlib import Path
import sys
import json

print("=" * 50)
print("BACKEND TEST")
print("=" * 50)

# Test 1: Check if exam files exist
print("\n1. Checking exam files...")
exam_files = {
    1: Path("Đề số 1") / "Đề số 1.docx",
    2: "Đề số 2.docx",
    3: "Đề số 3.docx",
}

for exam_id, file_path in exam_files.items():
    full_path = Path(__file__).parent / file_path
    exists = full_path.exists()
    print(f"   Exam {exam_id}: {file_path} -> {'✓' if exists else '✗'}")
    if exists:
        size = full_path.stat().st_size
        print(f"     Size: {size} bytes")

# Test 2: Load app and test _read_docx_text
print("\n2. Testing _read_docx_text function...")
try:
    from app import _read_docx_text
    
    exam_1_path = Path(__file__).parent / "Đề số 1" / "Đề số 1.docx"
    if exam_1_path.exists():
        content = _read_docx_text(str(exam_1_path))
        print(f"   ✓ Successfully read exam 1 content")
        print(f"   Content length: {len(content)} characters")
        print(f"   First 100 chars: {content[:100]}")
    else:
        print(f"   ✗ File not found: {exam_1_path}")
        
except Exception as e:
    print(f"   ✗ Error: {type(e).__name__}: {e}")
    import traceback
    traceback.print_exc()

# Test 3: Test Flask app
print("\n3. Testing Flask app initialization...")
try:
    from app import app
    with app.test_client() as client:
        print("   ✓ Flask app loaded successfully")
        
        # Test GET /api/exam-content/1
        print("\n4. Testing API endpoint GET /api/exam-content/1...")
        response = client.get('/api/exam-content/1')
        print(f"   Status code: {response.status_code}")
        
        if response.status_code == 200:
            data = response.get_json()
            if data and data.get('ok'):
                print(f"   ✓ API returned exam content successfully")
                print(f"   Content length: {len(data.get('content', ''))} characters")
            else:
                print(f"   ✗ API error: {data}")
        else:
            print(f"   ✗ API returned status {response.status_code}")
            print(f"   Response: {response.get_json()}")
            
except Exception as e:
    print(f"   ✗ Error: {type(e).__name__}: {e}")
    import traceback
    traceback.print_exc()

print("\n" + "=" * 50)
