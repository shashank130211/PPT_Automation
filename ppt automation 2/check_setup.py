"""
Test Script for Dynamic PPT Automation
Verifies that all required files and dependencies are in place
"""

import os
import sys
from pathlib import Path

def check_file_exists(filepath, description):
    """Check if a file exists and return status"""
    exists = os.path.exists(filepath)
    status = "✅" if exists else "❌"
    print(f"{status} {description}: {filepath}")
    return exists

def check_python_packages():
    """Check if required Python packages are installed"""
    packages = {
        'pandas': 'Data processing',
        'python-pptx': 'PowerPoint automation'
    }
    
    print("\n📦 Checking Python Packages:")
    all_ok = True
    
    for package, description in packages.items():
        try:
            __import__(package.replace('-', '_'))
            print(f"✅ {package}: {description}")
        except ImportError:
            print(f"❌ {package}: {description} (NOT INSTALLED)")
            all_ok = False
    
    return all_ok

def main():
    print("\n" + "="*60)
    print("🔍 DYNAMIC PPT AUTOMATION - SETUP CHECKER")
    print("="*60)
    
    base_dir = os.getcwd()
    print(f"\n📁 Working Directory: {base_dir}\n")
    
    # Check files
    print("📄 Checking Required Files:")
    files_ok = True
    files_ok &= check_file_exists(os.path.join(base_dir, "Ppt.py"), "Main Script")
    files_ok &= check_file_exists(os.path.join(base_dir, "template.pptx"), "PPT Template")
    files_ok &= check_file_exists(os.path.join(base_dir, "data.xlsx"), "Excel Data")
    
    # Check packages
    packages_ok = check_python_packages()
    
    # Summary
    print("\n" + "="*60)
    print("📋 SUMMARY:")
    print("="*60)
    
    if files_ok and packages_ok:
        print("✅ Everything is ready!")
        print("\nNext steps:")
        print("  1. Configure PPT_MAPPING in Ppt.py")
        print("  2. Run: python Ppt.py watch")
        print("  3. Update data.xlsx to see PPT auto-update\n")
        return 0
    else:
        print("⚠️  Some setup issues found:")
        if not files_ok:
            print("   - Missing required files")
            print("   - Make sure template.pptx and data.xlsx exist")
            print("   - Or run 'python Ppt.py guide' for instructions")
        if not packages_ok:
            print("   - Missing Python packages")
            print("   - Run: pip install pandas python-pptx")
        print()
        return 1

if __name__ == "__main__":
    sys.exit(main())
