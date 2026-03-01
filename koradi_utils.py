import pandas as pd
import numpy as np
from datetime import datetime
import re

class KoradiAnalysisUtils:
    """Advanced analysis utilities for Koradi project"""
    
    @staticmethod
    def parse_duration(duration_str):
        """Parse duration string like '1582 days' to integer"""
        if pd.isna(duration_str):
            return 0
        duration_str = str(duration_str).strip()
        match = re.search(r'(\d+)', duration_str)
        if match:
            return int(match.group(1))
        return 0
    
    @staticmethod
    def parse_date(date_val):
        """Parse date value safely"""
        if pd.isna(date_val) or date_val is None:
            return None
        if isinstance(date_val, str):
            try:
                return pd.to_datetime(date_val)
            except:
                return None
        if isinstance(date_val, (pd.Timestamp, datetime)):
            return date_val
        return None
    
    @staticmethod
    def analyze_by_area(excel_file, area_name=None):
        """
        Analyze project tasks by area
        Shows duration, tasks, and critical items in each area
        """
        tasks_df = pd.read_excel(excel_file, sheet_name='Task_Table1')
        
        if area_name:
            area_tasks = tasks_df[tasks_df['Area'] == area_name].dropna(subset=['ID'])
        else:
            area_tasks = tasks_df.dropna(subset=['Area', 'ID'])
        
        print("\n" + "="*70)
        print(f"AREA-WISE ANALYSIS" + (f": {area_name}" if area_name else ""))
        print("="*70)
        
        areas = area_tasks['Area'].unique()
        
        for area in sorted(areas):
            if pd.isna(area):
                continue
            
            area_data = area_tasks[area_tasks['Area'] == area]
            
            task_count = len(area_data)
            total_duration_u11 = area_data['Duration U-11'].apply(
                KoradiAnalysisUtils.parse_duration).sum()
            total_duration_u12 = area_data['Duration U-12'].apply(
                KoradiAnalysisUtils.parse_duration).sum()
            duration_change = total_duration_u12 - total_duration_u11
            
            print(f"\n📍 {area}")
            print(f"   Tasks: {task_count}")
            print(f"   Duration U-11: {total_duration_u11} days")
            print(f"   Duration U-12: {total_duration_u12} days")
            print(f"   Change: {duration_change:+d} days ({duration_change/total_duration_u11*100:+.1f}%)" 
                  if total_duration_u11 > 0 else "   Change: N/A")
            
            # Show longest tasks in this area
            area_data_copy = area_data.copy()
            area_data_copy['Duration'] = area_data_copy['Duration U-11'].apply(
                KoradiAnalysisUtils.parse_duration)
            
            top_tasks = area_data_copy.nlargest(3, 'Duration')[['ID', 'Name', 'Duration']]
            if len(top_tasks) > 0:
                print(f"   Top tasks:")
                for _, task in top_tasks.iterrows():
                    print(f"      - ID {int(task['ID'])}: {task['Name'][:40]}")
                    print(f"        Duration: {int(task['Duration'])} days")
    
    @staticmethod
    def analyze_by_activity(excel_file):
        """
        Analyze project tasks by activity type
        Shows Engineering, Manufacturing, Supply, Erection breakdown
        """
        tasks_df = pd.read_excel(excel_file, sheet_name='Task_Table1')
        valid_tasks = tasks_df.dropna(subset=['Activity', 'ID'])
        
        print("\n" + "="*70)
        print("ACTIVITY-WISE ANALYSIS")
        print("="*70)
        
        activities = valid_tasks['Activity'].unique()
        
        activity_summary = []
        
        for activity in sorted(activities):
            if pd.isna(activity):
                continue
            
            activity_data = valid_tasks[valid_tasks['Activity'] == activity]
            
            task_count = len(activity_data)
            total_duration_u11 = activity_data['Duration U-11'].apply(
                KoradiAnalysisUtils.parse_duration).sum()
            total_duration_u12 = activity_data['Duration U-12'].apply(
                KoradiAnalysisUtils.parse_duration).sum()
            duration_change = total_duration_u12 - total_duration_u11
            
            activity_summary.append({
                'Activity': activity,
                'Tasks': task_count,
                'Duration U-11': total_duration_u11,
                'Duration U-12': total_duration_u12,
                'Change': duration_change
            })
            
            print(f"\n🎯 {activity}")
            print(f"   Tasks: {task_count}")
            print(f"   Duration U-11: {total_duration_u11} days")
            print(f"   Duration U-12: {total_duration_u12} days")
            print(f"   Change: {duration_change:+d} days" + 
                  (f" ({duration_change/total_duration_u11*100:+.1f}%)" 
                   if total_duration_u11 > 0 else ""))
        
        return pd.DataFrame(activity_summary)
    
    @staticmethod
    def identify_schedule_bottlenecks(excel_file):
        """
        Identify critical bottlenecks in the schedule
        Shows tasks with many predecessors, long durations, and high variance
        """
        tasks_df = pd.read_excel(excel_file, sheet_name='Task_Table1')
        valid_tasks = tasks_df.dropna(subset=['ID', 'Name'])
        
        print("\n" + "="*70)
        print("SCHEDULE BOTTLENECKS")
        print("="*70)
        
        bottlenecks = []
        
        # 1. High dependency tasks
        print(f"\n🔗 HIGH DEPENDENCY TASKS (Many predecessors):")
        
        for _, task in valid_tasks.iterrows():
            if pd.notna(task['Predecessors']):
                preds = str(task['Predecessors']).split(',')
                if len(preds) > 8:
                    bottlenecks.append({
                        'type': 'High Dependency',
                        'task_id': int(task['ID']),
                        'task_name': task['Name'],
                        'metric': f"{len(preds)} predecessors",
                        'severity': 'High' if len(preds) > 15 else 'Medium'
                    })
                    
                    print(f"   ID {int(task['ID'])}: {len(preds)} predecessors")
                    print(f"      {task['Name'][:50]}")
                    print(f"      Severity: High (delay in any predecessor = delay here)\n")
        
        # 2. Long duration tasks
        print(f"\n⏱️ LONG DURATION TASKS (>300 days):")
        
        valid_tasks['Duration'] = valid_tasks['Duration U-11'].apply(
            KoradiAnalysisUtils.parse_duration)
        long_tasks = valid_tasks[valid_tasks['Duration'] > 300].nlargest(5, 'Duration')
        
        for _, task in long_tasks.iterrows():
            bottlenecks.append({
                'type': 'Long Duration',
                'task_id': int(task['ID']),
                'task_name': task['Name'],
                'metric': f"{int(task['Duration'])} days",
                'severity': 'High'
            })
            
            print(f"   ID {int(task['ID'])}: {int(task['Duration'])} days")
            print(f"      {task['Name'][:50]}")
            print(f"      {task.get('Area', 'N/A')}\n")
        
        # 3. High variance tasks
        print(f"\n📊 HIGH VARIANCE TASKS (U-11 vs U-12):")
        
        valid_tasks['Duration_U12'] = valid_tasks['Duration U-12'].apply(
            KoradiAnalysisUtils.parse_duration)
        valid_tasks['Variance'] = abs(valid_tasks['Duration_U12'] - valid_tasks['Duration'])
        
        high_var = valid_tasks[valid_tasks['Variance'] > 100].nlargest(5, 'Variance')
        
        for _, task in high_var.iterrows():
            variance_pct = task['Variance'] / task['Duration'] * 100 if task['Duration'] > 0 else 0
            bottlenecks.append({
                'type': 'High Variance',
                'task_id': int(task['ID']),
                'task_name': task['Name'],
                'metric': f"{int(task['Variance'])} days ({variance_pct:.0f}%)",
                'severity': 'Critical'
            })
            
            print(f"   ID {int(task['ID'])}: {int(task['Variance'])} days variance")
            print(f"      {task['Name'][:50]}")
            print(f"      U-11: {int(task['Duration'])} days → U-12: {int(task['Duration_U12'])} days\n")
        
        return pd.DataFrame(bottlenecks)
    
    @staticmethod
    def timeline_analysis(excel_file):
        """
        Analyze project timeline and milestones
        Shows phase durations and critical dates
        """
        tasks_df = pd.read_excel(excel_file, sheet_name='Task_Table1')
        valid_tasks = tasks_df.dropna(subset=['Start_Date_U-11', 'Finish_Date_U-11'])
        
        print("\n" + "="*70)
        print("PROJECT TIMELINE ANALYSIS")
        print("="*70)
        
        # Find project start and end dates
        start_dates_u11 = valid_tasks['Start_Date_U-11'].apply(
            KoradiAnalysisUtils.parse_date).dropna()
        finish_dates_u11 = valid_tasks['Finish_Date_U-11'].apply(
            KoradiAnalysisUtils.parse_date).dropna()
        
        if len(start_dates_u11) > 0 and len(finish_dates_u11) > 0:
            project_start_u11 = start_dates_u11.min()
            project_end_u11 = finish_dates_u11.max()
            
            print(f"\n📅 UNIT-11 TIMELINE:")
            print(f"   Project Start: {project_start_u11.strftime('%d-%b-%Y')}")
            print(f"   Project End: {project_end_u11.strftime('%d-%b-%Y')}")
            print(f"   Total Duration: {(project_end_u11 - project_start_u11).days} days")
        
        # U-12 Timeline
        start_dates_u12 = valid_tasks['Start U-12'].apply(
            KoradiAnalysisUtils.parse_date).dropna()
        finish_dates_u12 = valid_tasks['Finish U12'].apply(
            KoradiAnalysisUtils.parse_date).dropna()
        
        if len(start_dates_u12) > 0 and len(finish_dates_u12) > 0:
            project_start_u12 = start_dates_u12.min()
            project_end_u12 = finish_dates_u12.max()
            
            print(f"\n📅 UNIT-12 TIMELINE:")
            print(f"   Project Start: {project_start_u12.strftime('%d-%b-%Y')}")
            print(f"   Project End: {project_end_u12.strftime('%d-%b-%Y')}")
            print(f"   Total Duration: {(project_end_u12 - project_start_u12).days} days")
            
            # Compare
            if project_start_u11 and project_start_u12:
                start_diff = (project_start_u12 - project_start_u11).days
                print(f"\n   Start Date Difference: {start_diff:+d} days")
            
            if project_end_u11 and project_end_u12:
                end_diff = (project_end_u12 - project_end_u11).days
                print(f"   End Date Difference: {end_diff:+d} days")
    
    @staticmethod
    def vendor_analysis(excel_file):
        """
        Analyze tasks by vendor location
        Shows vendor workload and potential resource constraints
        """
        tasks_df = pd.read_excel(excel_file, sheet_name='Task_Table1')
        vendor_tasks = tasks_df.dropna(subset=['Vendor Location', 'ID'])
        
        print("\n" + "="*70)
        print("VENDOR/LOCATION ANALYSIS")
        print("="*70)
        
        vendors = vendor_tasks['Vendor Location'].unique()
        
        vendor_summary = []
        
        for vendor in sorted(vendors):
            if pd.isna(vendor):
                continue
            
            vendor_data = vendor_tasks[vendor_tasks['Vendor Location'] == vendor]
            
            task_count = len(vendor_data)
            total_duration_u11 = vendor_data['Duration U-11'].apply(
                KoradiAnalysisUtils.parse_duration).sum()
            total_duration_u12 = vendor_data['Duration U-12'].apply(
                KoradiAnalysisUtils.parse_duration).sum()
            
            vendor_summary.append({
                'Vendor/Location': vendor,
                'Tasks': task_count,
                'Duration U-11': total_duration_u11,
                'Duration U-12': total_duration_u12,
            })
            
            print(f"\n🏢 {vendor}")
            print(f"   Tasks: {task_count}")
            print(f"   Cumulative Duration U-11: {total_duration_u11} days")
            print(f"   Cumulative Duration U-12: {total_duration_u12} days")
            print(f"   Resource Utilization: {'Heavy' if total_duration_u11 > 500 else 'Moderate'}")
        
        return pd.DataFrame(vendor_summary)
    
    @staticmethod
    def export_analysis_report(excel_file, output_file=None):
        """
        Generate comprehensive analysis report and save to new Excel
        """
        if output_file is None:
            output_file = 'Koradi_Analysis_Report.xlsx'
        
        print(f"\n📝 Generating comprehensive report: {output_file}")
        
        tasks_df = pd.read_excel(excel_file, sheet_name='Task_Table1')
        
        # Create analysis sheets
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            
            # 1. Schedule Variance
            variance_data = []
            for _, task in tasks_df.dropna(subset=['ID']).iterrows():
                duration_u11 = KoradiAnalysisUtils.parse_duration(task['Duration U11'])
                duration_u12 = KoradiAnalysisUtils.parse_duration(task['Duration U-12'])
                
                variance_data.append({
                    'Task ID': int(task['ID']),
                    'Task Name': task['Name'],
                    'Area': task.get('Area', ''),
                    'Activity': task.get('Activity', ''),
                    'Duration U-11': duration_u11,
                    'Duration U-12': duration_u12,
                    'Duration Change': duration_u12 - duration_u11,
                    'Predecessors': task['Predecessors'],
                    'Successors': task['Successors']
                })
            
            variance_df = pd.DataFrame(variance_data)
            variance_df.to_excel(writer, sheet_name='Variance_Analysis', index=False)
            
            # 2. Activity Summary
            activity_summary = KoradiAnalysisUtils.analyze_by_activity(excel_file)
            activity_summary.to_excel(writer, sheet_name='Activity_Summary', index=False)
            
            # 3. Vendor Summary
            vendor_summary = KoradiAnalysisUtils.vendor_analysis(excel_file)
            vendor_summary.to_excel(writer, sheet_name='Vendor_Summary', index=False)
            
            # 4. Bottlenecks
            bottlenecks = KoradiAnalysisUtils.identify_schedule_bottlenecks(excel_file)
            bottlenecks.to_excel(writer, sheet_name='Bottlenecks', index=False)
        
        print(f"✓ Report saved to: {output_file}")
        return output_file

# Example usage
if __name__ == "__main__":
    excel_file = 'Master_File_U-11___U-12_L3.xlsx'
    
    print("🔍 KORADI PROJECT - ADVANCED ANALYSIS UTILITIES\n")
    
    # Run various analyses
    KoradiAnalysisUtils.analyze_by_area(excel_file)
    KoradiAnalysisUtils.analyze_by_activity(excel_file)
    KoradiAnalysisUtils.identify_schedule_bottlenecks(excel_file)
    KoradiAnalysisUtils.timeline_analysis(excel_file)
    KoradiAnalysisUtils.vendor_analysis(excel_file)
    
    # Generate comprehensive report
    KoradiAnalysisUtils.export_analysis_report(excel_file)
    
    print("\n✅ Analysis complete!")
