#!/usr/bin/env python3
"""
Find duplicate files in enhanced copier logs
"""

import json
import re
from collections import Counter, defaultdict

def extract_file_paths_from_log(log_file):
    """Extract all successfully copied file paths from enhanced copier log"""
    file_paths = []
    
    with open(log_file, 'r') as f:
        for line in f:
            # Look for successful copy messages
            if "📄 COPIED:" in line:
                # Extract file path from log line
                # Format: timestamp - INFO - 📄 COPIED: path/to/file.ext
                match = re.search(r'📄 COPIED: (.*?)$', line)
                if match:
                    file_path = match.group(1).strip()
                    file_paths.append(file_path)
    
    return file_paths

def find_duplicates(file_paths):
    """Find duplicate file paths and analyze them"""
    path_counts = Counter(file_paths)
    duplicates = {path: count for path, count in path_counts.items() if count > 1}
    
    return duplicates, path_counts

def analyze_inventory_vs_log():
    """Compare inventory file with log extractions"""
    print("🔍 Analyzing Enhanced Copier Log for Duplicates")
    print("=" * 60)
    
    # Extract from log file
    log_file = "enhanced_copier_d4ads.out"
    print(f"📋 Extracting file paths from: {log_file}")
    
    try:
        file_paths = extract_file_paths_from_log(log_file)
        print(f"📊 Total file entries found in log: {len(file_paths)}")
        
        # Find duplicates
        duplicates, path_counts = find_duplicates(file_paths)
        
        if duplicates:
            print(f"\n❌ Found {len(duplicates)} duplicate file paths:")
            print(f"📈 Total duplicate entries: {sum(duplicates.values()) - len(duplicates)}")
            
            # Show top duplicates
            sorted_dups = sorted(duplicates.items(), key=lambda x: x[1], reverse=True)
            print(f"\n🔝 Top 10 Most Duplicated Files:")
            for i, (path, count) in enumerate(sorted_dups[:10], 1):
                print(f"{i:2d}. {path} (copied {count} times)")
            
            # Analyze duplicate patterns
            print(f"\n📋 Duplicate Analysis:")
            total_extra_copies = sum(count - 1 for count in duplicates.values())
            print(f"   - Files with duplicates: {len(duplicates)}")
            print(f"   - Extra copies made: {total_extra_copies}")
            print(f"   - Unique files copied: {len(path_counts)}")
            
            # Check if this explains the discrepancy
            discrepancy = 103067 - 99666  # copier vs planner
            print(f"\n🔢 Discrepancy Analysis:")
            print(f"   - Enhanced copier total: 103,067")
            print(f"   - Migration planner total: 99,666") 
            print(f"   - Difference: +{discrepancy}")
            print(f"   - Extra copies found: {total_extra_copies}")
            print(f"   - Duplicates explain: {(total_extra_copies/discrepancy*100):.1f}% of discrepancy")
            
        else:
            print("\n✅ No duplicate file paths found in log")
            print("🤔 Discrepancy may be due to:")
            print("   - Different file discovery scope")
            print("   - Timing differences (files added between runs)")
            print("   - Different folder inclusion/exclusion logic")
        
        # Show sample of paths for verification
        print(f"\n📄 Sample file paths from log:")
        for i, path in enumerate(file_paths[:10], 1):
            print(f"{i:2d}. {path}")
            
    except FileNotFoundError:
        print(f"❌ Log file not found: {log_file}")
        print("Available log files:")
        import os
        for file in os.listdir('.'):
            if 'enhanced' in file and '.out' in file:
                print(f"   - {file}")

if __name__ == "__main__":
    analyze_inventory_vs_log()