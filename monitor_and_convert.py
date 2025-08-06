#!/usr/bin/env python3
"""
Monitor Background Migration Planner and Auto-Convert to Excel
Watches for completion of background migration planner and automatically generates Excel reports
"""

import time
import subprocess
import os
import glob
from datetime import datetime

def check_process_running(process_name):
    """Check if a process is still running"""
    try:
        result = subprocess.run(['pgrep', '-f', process_name], capture_output=True, text=True)
        return len(result.stdout.strip()) > 0
    except:
        return False

def get_latest_plan_file():
    """Get the most recent migration plan file"""
    plan_files = glob.glob("PRODUCTION_Documents_Plan_*.json")
    if plan_files:
        # Sort by modification time, newest first
        plan_files.sort(key=os.path.getmtime, reverse=True)
        return plan_files[0]
    return None

def convert_to_excel(plan_file):
    """Convert migration plan to Excel"""
    try:
        from excel_log_converter import ExcelLogConverter
        converter = ExcelLogConverter()
        excel_file = converter.convert_migration_plan_json(plan_file)
        return excel_file
    except Exception as e:
        print(f"❌ Excel conversion error: {e}")
        return None

def main():
    print("🔍 Migration Planner Monitor & Excel Converter")
    print("=" * 60)
    print("📊 Watching for background migration planner completion...")
    print("📋 Will automatically generate Excel report when finished")
    print("=" * 60)
    
    process_name = "LEDMigrationPlanner.py"
    check_interval = 30  # Check every 30 seconds
    last_plan_file = None
    
    while True:
        current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Check if process is still running
        if check_process_running(process_name):
            print(f"[{current_time}] ⏳ Migration planner still running... (checking again in {check_interval}s)")
        else:
            print(f"[{current_time}] 🏁 Migration planner process completed!")
            
            # Check for new plan file
            latest_plan = get_latest_plan_file()
            
            if latest_plan and latest_plan != last_plan_file:
                print(f"[{current_time}] 📄 New plan file detected: {latest_plan}")
                print(f"[{current_time}] 📊 Converting to Excel...")
                
                excel_file = convert_to_excel(latest_plan)
                
                if excel_file:
                    print(f"[{current_time}] ✅ Excel conversion completed!")
                    print(f"[{current_time}] 📁 Files ready for team review:")
                    print(f"[{current_time}]    JSON: {latest_plan}")
                    print(f"[{current_time}]    Excel: {excel_file}")
                    
                    # Get file sizes for summary
                    json_size = os.path.getsize(latest_plan) / (1024*1024)  # MB
                    excel_size = os.path.getsize(excel_file) / (1024*1024)  # MB
                    
                    print(f"[{current_time}] 📊 File sizes:")
                    print(f"[{current_time}]    JSON: {json_size:.1f} MB")
                    print(f"[{current_time}]    Excel: {excel_size:.1f} MB")
                    
                else:
                    print(f"[{current_time}] ❌ Excel conversion failed")
                
                last_plan_file = latest_plan
                break
            elif latest_plan:
                print(f"[{current_time}] ⚠️ Plan file exists but unchanged: {latest_plan}")
                break
            else:
                print(f"[{current_time}] ⚠️ Process completed but no plan file found")
                print(f"[{current_time}] 💡 Check migration_planner_bg.log for any errors")
                break
        
        time.sleep(check_interval)
    
    print(f"\n🎉 Monitoring completed!")
    print(f"📋 Migration plan and Excel files are ready for production review")

if __name__ == "__main__":
    main()