import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime, timedelta
import re
import numpy as np

class KoradiProjectAnalyzer:
    def __init__(self, excel_file):
        self.excel_file = excel_file
        self.tasks_df = None
        self.analysis_u11 = None
        self.analysis_u12 = None
        
    def load_data(self):
        """Load project data from Master_File"""
        try:
            # Load main task table
            self.tasks_df = pd.read_excel(self.excel_file, sheet_name='Task_Table1')
            
            print("✓ Data loaded successfully")
            print(f"  - Found {len(self.tasks_df)} total tasks/rows")
            print(f"  - Columns: {len(self.tasks_df.columns)}")
            
            # Display key info
            print(f"\n📊 Project Information:")
            print(f"  Project: {self.tasks_df.iloc[0]['Name'] if len(self.tasks_df) > 0 else 'Unknown'}")
            
            return True
        except Exception as e:
            print(f"✗ Error loading data: {e}")
            return False
    
    def parse_duration(self, duration_str):
        """Parse duration string like '1582 days' to integer"""
        if pd.isna(duration_str):
            return 0
        
        duration_str = str(duration_str).strip()
        
        # Extract number from string like "1582 days"
        match = re.search(r'(\d+)', duration_str)
        if match:
            return int(match.group(1))
        return 0
    
    def parse_date(self, date_val):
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
    
    def parse_predecessors(self, pred_str):
        """
        Parse predecessor string
        Format: "5FS+59 days,9FS+89 days,11FS+393 days,13FS+646 days"
        or simple: "131,132,133,134"
        Returns list of (task_id, lag_days)
        """
        if pd.isna(pred_str) or pred_str == '':
            return []
        
        pred_str = str(pred_str).strip()
        predecessors = []
        
        for item in pred_str.split(','):
            item = item.strip()
            if not item:
                continue
            
            # Parse format: "5FS+59 days" or "131"
            # Extract task ID and lag days
            match = re.match(r'(\d+)(?:FS\+(\d+)\s*days)?', item)
            if match:
                task_id = int(match.group(1))
                lag_days = int(match.group(2)) if match.group(2) else 0
                predecessors.append((task_id, lag_days))
        
        return predecessors
    
    def calculate_schedule_variance(self):
        """
        Calculate schedule variance between U-11 and U-12
        Shows which tasks have changed in duration or dates
        """
        print("\n" + "="*70)
        print("SCHEDULE VARIANCE ANALYSIS (U-11 vs U-12)")
        print("="*70)
        
        # Filter tasks with valid data
        valid_tasks = self.tasks_df.dropna(subset=['ID', 'Name'])
        
        variances = []
        
        for _, task in valid_tasks.iterrows():
            task_id = int(task['ID']) if pd.notna(task['ID']) else None
            task_name = task['Name']
            
            # Get durations
            duration_u11 = self.parse_duration(task['Duration U11'])
            duration_u12 = self.parse_duration(task['Duration U-12'])
            
            # Get dates
            start_u11 = self.parse_date(task['Start_Date_U-11'])
            start_u12 = self.parse_date(task['Start U-12'])
            finish_u11 = self.parse_date(task['Finish_Date_U-11'])
            finish_u12 = self.parse_date(task['Finish U12'])
            
            if start_u11 and start_u12:
                start_variance = (start_u12 - start_u11).days
            else:
                start_variance = None
            
            if finish_u11 and finish_u12:
                finish_variance = (finish_u12 - finish_u11).days
            else:
                finish_variance = None
            
            duration_variance = duration_u12 - duration_u11
            
            # Record variance
            if start_variance is not None or finish_variance is not None or duration_variance != 0:
                variances.append({
                    'ID': task_id,
                    'Name': task_name,
                    'Duration U11': duration_u11,
                    'Duration U12': duration_u12,
                    'Duration Change': duration_variance,
                    'Start Variance (days)': start_variance,
                    'Finish Variance (days)': finish_variance,
                    'Area': task.get('Area', ''),
                    'Activity': task.get('Activity', '')
                })
        
        variance_df = pd.DataFrame(variances)
        
        # Identify critical variances
        if len(variance_df) > 0:
            print(f"\n⚠️  SIGNIFICANT CHANGES (Duration change > 50 days):")
            significant = variance_df[abs(variance_df['Duration Change']) > 50].sort_values('Duration Change', ascending=False)
            
            if len(significant) > 0:
                for _, row in significant.head(10).iterrows():
                    change = row['Duration Change']
                    direction = "📈 Increased" if change > 0 else "📉 Decreased"
                    print(f"   [{direction}] ID {row['ID']}: {row['Name']}")
                    print(f"         Duration change: {change:+d} days")
                    if pd.notna(row['Start Variance (days)']):
                        print(f"         Start shift: {row['Start Variance (days)']:+d} days")
                    if pd.notna(row['Finish Variance (days)']):
                        print(f"         Finish shift: {row['Finish Variance (days)']:+d} days")
            else:
                print("   No significant duration changes found")
        
        return variance_df
    
    def identify_critical_areas(self):
        """
        Identify critical areas and bottlenecks in the project
        """
        print("\n" + "="*70)
        print("CRITICAL AREAS & CONSTRAINTS")
        print("="*70)
        
        valid_tasks = self.tasks_df.dropna(subset=['Area', 'Start_Date_U-11'])
        
        # Group by area
        area_analysis = valid_tasks.groupby('Area').agg({
            'ID': 'count',
            'Duration U-11': lambda x: self.parse_duration(x.iloc[0]) if len(x) > 0 else 0,
        }).rename(columns={'ID': 'Task Count', 'Duration U-11': 'Duration'})
        
        print(f"\n📋 Tasks by Area:")
        for area, row in area_analysis.iterrows():
            print(f"   • {area}: {int(row['Task Count'])} tasks")
        
        # Identify long duration activities
        print(f"\n⏱️  LONGEST DURATION ACTIVITIES (U-11):")
        long_tasks = valid_tasks.copy()
        long_tasks['Duration'] = long_tasks['Duration U-11'].apply(self.parse_duration)
        long_tasks = long_tasks.nlargest(10, 'Duration')[['ID', 'Name', 'Duration U-11', 'Area']]
        
        for idx, (_, task) in enumerate(long_tasks.iterrows(), 1):
            duration = self.parse_duration(task['Duration U-11'])
            print(f"   {idx}. ID {task['ID']}: {task['Name'][:50]}")
            print(f"      Duration: {duration} days | Area: {task['Area']}")
        
        return area_analysis
    
    def identify_constraints_and_risks(self):
        """
        Identify project constraints and risks based on data
        """
        print("\n" + "="*70)
        print("IDENTIFIED CONSTRAINTS & RISKS")
        print("="*70)
        
        constraints = []
        
        valid_tasks = self.tasks_df.dropna(subset=['ID', 'Name'])
        
        # 1. Tasks with high variance between U11 and U12
        for _, task in valid_tasks.iterrows():
            duration_u11 = self.parse_duration(task['Duration U11'])
            duration_u12 = self.parse_duration(task['Duration U-12'])
            
            if duration_u11 > 0 and abs(duration_u12 - duration_u11) > 100:
                variance_pct = abs(duration_u12 - duration_u11) / duration_u11 * 100
                constraints.append({
                    'constraint_type': 'Schedule Variance',
                    'severity': 'Critical' if variance_pct > 50 else 'High',
                    'task_id': int(task['ID']),
                    'description': f"Task {task['ID']}: Duration variance of {variance_pct:.0f}%",
                    'impact': 'May indicate resource or planning issues',
                    'task_name': task['Name']
                })
        
        # 2. Tasks with many predecessors (high dependency)
        for _, task in valid_tasks.iterrows():
            if pd.notna(task['Predecessors']):
                predecessors = task['Predecessors']
                pred_count = len(str(predecessors).split(','))
                
                if pred_count > 5:
                    constraints.append({
                        'constraint_type': 'High Dependency',
                        'severity': 'High' if pred_count > 10 else 'Medium',
                        'task_id': int(task['ID']),
                        'description': f"Task {task['ID']}: Has {pred_count} predecessor dependencies",
                        'impact': 'Delay in any predecessor will delay this task',
                        'task_name': task['Name']
                    })
        
        # 3. Identify vendor/location constraints
        vendor_tasks = valid_tasks.dropna(subset=['Vendor Location'])
        if len(vendor_tasks) > 0:
            vendor_counts = vendor_tasks['Vendor Location'].value_counts()
            
            print(f"\n🏢 VENDOR/LOCATION CONSTRAINTS:")
            for vendor, count in vendor_counts.head(5).items():
                print(f"   • {vendor}: {count} tasks")
                
                # Check if tasks from same vendor have overlapping dates
                vendor_data = vendor_tasks[vendor_tasks['Vendor Location'] == vendor]
                total_duration = vendor_data['Duration U-11'].apply(self.parse_duration).sum()
                print(f"     Total duration: {total_duration} days (potential resource constraint)")
        
        # Print summary
        print(f"\n⚠️  CONSTRAINT SUMMARY:")
        print(f"   Found {len(constraints)} constraints")
        
        if constraints:
            severity_counts = {}
            for c in constraints:
                sev = c['severity']
                severity_counts[sev] = severity_counts.get(sev, 0) + 1
            
            for severity, count in sorted(severity_counts.items(), reverse=True):
                print(f"   • {severity}: {count}")
        
        return constraints
    
    def suggest_expedite_measures(self):
        """
        Suggest measures to expedite project execution
        """
        print("\n" + "="*70)
        print("SUGGESTED EXPEDITE MEASURES")
        print("="*70)
        
        measures = []
        valid_tasks = self.tasks_df.dropna(subset=['ID', 'Name', 'Duration U11'])
        
        # 1. Identify long-duration critical activities that can be compressed
        print(f"\n🚀 COMPRESSION OPPORTUNITIES:")
        
        long_duration = valid_tasks.copy()
        long_duration['Duration'] = long_duration['Duration U11'].apply(self.parse_duration)
        long_duration = long_duration[long_duration['Duration'] > 100]
        
        for _, task in long_duration.nlargest(10, 'Duration').iterrows():
            duration = self.parse_duration(task['Duration U11'])
            compression_days = int(duration * 0.15)  # Suggest 15% reduction
            
            measures.append({
                'measure_type': 'Duration Compression',
                'task_id': int(task['ID']),
                'task_name': task['Name'],
                'priority': 'HIGH',
                'action': f"Compress duration by {compression_days} days (15% reduction)",
                'method': 'Allocate additional resources, implement parallel work',
                'current_duration': duration,
                'target_duration': duration - compression_days
            })
            
            print(f"   ID {task['ID']}: {task['Name'][:45]}")
            print(f"      Current: {duration} days → Target: {duration - compression_days} days")
            print(f"      Method: Add resources/parallel work\n")
        
        # 2. Early start opportunities
        print(f"\n⏰ EARLY START OPPORTUNITIES:")
        start_u11 = valid_tasks['Start_Date_U-11'].apply(self.parse_date)
        start_u12 = valid_tasks['Start U-12'].apply(self.parse_date)
        
        early_start_possible = []
        for idx, task in valid_tasks.iterrows():
            s11 = self.parse_date(task['Start_Date_U-11'])
            s12 = self.parse_date(task['Start U-12'])
            
            if s11 and s12 and s12 > s11:
                days_later = (s12 - s11).days
                if days_later > 30:
                    early_start_possible.append({
                        'task_id': int(task['ID']),
                        'task_name': task['Name'],
                        'potential_days': days_later
                    })
        
        if early_start_possible:
            for item in sorted(early_start_possible, key=lambda x: x['potential_days'], reverse=True)[:5]:
                print(f"   ID {item['task_id']}: Can start {item['potential_days']} days earlier")
                print(f"      Task: {item['task_name'][:50]}")
        else:
            print("   No significant early start opportunities identified")
        
        # 3. Parallel work opportunities
        print(f"\n🔄 PARALLEL WORK OPPORTUNITIES:")
        print("   Review tasks with no dependencies or minimal lag times")
        
        no_pred = valid_tasks[valid_tasks['Predecessors'].isna()]
        print(f"   Found {len(no_pred)} tasks with no predecessors - can start immediately")
        
        return measures
    
    def generate_summary_metrics(self):
        """Generate overall project metrics"""
        print("\n" + "="*70)
        print("PROJECT METRICS SUMMARY")
        print("="*70)
        
        valid_tasks = self.tasks_df.dropna(subset=['ID', 'Duration U11'])
        
        # Total project duration
        total_u11 = valid_tasks['Duration U11'].apply(self.parse_duration).sum()
        total_u12 = valid_tasks['Duration U-12'].apply(self.parse_duration).sum()
        
        # Task counts by activity
        activities = valid_tasks['Activity'].value_counts()
        areas = valid_tasks['Area'].value_counts()
        
        print(f"\n📊 OVERALL STATISTICS:")
        print(f"   Total Tasks: {len(valid_tasks)}")
        print(f"   Total Duration U-11: {total_u11:,} days")
        print(f"   Total Duration U-12: {total_u12:,} days")
        print(f"   Duration Change: {total_u12 - total_u11:+,} days")
        
        print(f"\n🎯 ACTIVITY BREAKDOWN:")
        for activity, count in activities.head(5).items():
            print(f"   • {activity}: {count} tasks")
        
        print(f"\n📍 AREA BREAKDOWN:")
        for area, count in areas.head(5).items():
            if pd.notna(area):
                print(f"   • {area}: {count} tasks")
    
    def write_analysis_to_excel(self, variance_df, constraints):
        """Write analysis results to Excel"""
        try:
            # Load existing workbook
            with pd.ExcelWriter(self.excel_file, engine='openpyxl', mode='a', 
                               if_sheet_exists='replace') as writer:
                # Write variance analysis
                variance_df.to_excel(writer, sheet_name='Schedule_Variance_Analysis', index=False)
            
            # Format the new sheets
            wb = openpyxl.load_workbook(self.excel_file)
            
            # Format Schedule Variance Analysis sheet
            if 'Schedule_Variance_Analysis' in wb.sheetnames:
                ws = wb['Schedule_Variance_Analysis']
                self._format_worksheet(ws, highlight_changes=True)
            
            wb.save(self.excel_file)
            print(f"\n✓ Analysis written to 'Schedule_Variance_Analysis' sheet")
            
        except Exception as e:
            print(f"✗ Error writing to Excel: {e}")
            return False
        
        return True
    
    def _format_worksheet(self, ws, highlight_changes=False):
        """Format worksheet with styling"""
        # Define styles
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Format header
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = border
        
        # Format data rows
        red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
        green_fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(horizontal='left', vertical='center')
                
                # Highlight significant changes
                if highlight_changes and cell.column == 5:  # Duration Change column
                    try:
                        val = float(cell.value) if cell.value else 0
                        if val > 50:
                            cell.fill = red_fill
                            cell.font = Font(color="FFFFFF")
                        elif val < -50:
                            cell.fill = green_fill
                            cell.font = Font(color="FFFFFF")
                    except:
                        pass
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width

def main():
    print("🚀 KORADI POWER PLANT PROJECT ANALYZER - L3 SCHEDULE")
    print("=" * 70)
    print()
    
    # Initialize analyzer
    excel_file = 'Master_File_U-11___U-12_L3.xlsx'
    analyzer = KoradiProjectAnalyzer(excel_file)
    
    # Load data
    if not analyzer.load_data():
        return
    
    # Run analysis
    print("\n🔍 ANALYZING PROJECT...\n")
    
    variance_df = analyzer.calculate_schedule_variance()
    analyzer.identify_critical_areas()
    constraints = analyzer.identify_constraints_and_risks()
    analyzer.suggest_expedite_measures()
    analyzer.generate_summary_metrics()
    
    # Write results
    analyzer.write_analysis_to_excel(variance_df, constraints)
    
    print("\n" + "="*70)
    print("✅ ANALYSIS COMPLETE!")
    print("="*70)
    print("\n📌 Key Outputs:")
    print("   • Schedule_Variance_Analysis sheet: Detailed U-11 vs U-12 comparison")
    print("   • Console output: Summary of constraints and recommendations")
    print("   • Check critical areas for project delays")
    print()

if __name__ == "__main__":
    main()
