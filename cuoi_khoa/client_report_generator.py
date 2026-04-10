"""
CLIENT PROGRESS REPORT GENERATOR
Automation project for THE VAULTS

Tự động tạo báo cáo tiến độ coaching cho clients
"""

import pandas as pd
import xlsxwriter
from datetime import datetime, timedelta
import json
import os
from pathlib import Path

class ClientReportGenerator:
    """
    Automated Client Progress Report Generator
    
    Features:
    - Generate professional Excel reports
    - Multiple charts & visualizations
    - Batch processing for multiple clients
    - Auto-calculate metrics & KPIs
    """
    
    def __init__(self, output_dir="/mnt/user-data/outputs/client_reports"):
        self.output_dir = output_dir
        Path(output_dir).mkdir(parents=True, exist_ok=True)
        
    def load_client_data(self, client_name=None):
        """
        Load client data from JSON or generate sample data
        
        In production: Connect to Notion API
        For demo: Use sample data
        """
        # Sample data for demonstration
        sample_data = {
            "John Nguyen": {
                "email": "john@example.com",
                "package": "Virtual COO 90-day",
                "start_date": "2026-01-15",
                "sessions_completed": 8,
                "sessions_total": 12,
                "revenue_target": 50000,
                "revenue_current": 38000,
                "goals": [
                    {"goal": "Launch new service", "status": "Completed", "completion": 100},
                    {"goal": "Hire 2 team members", "status": "In Progress", "completion": 50},
                    {"goal": "Build email list to 1000", "status": "In Progress", "completion": 75},
                    {"goal": "Create content calendar", "status": "Completed", "completion": 100},
                    {"goal": "Setup CRM system", "status": "Not Started", "completion": 0}
                ],
                "metrics": {
                    "Client Satisfaction": 9.2,
                    "Goal Achievement": 65,
                    "Session Attendance": 100,
                    "Action Item Completion": 80,
                    "ROI": 180
                },
                "notes": [
                    {"date": "2026-03-01", "note": "Excellent progress on service launch"},
                    {"date": "2026-03-15", "note": "Hiring process going well, 2 candidates shortlisted"},
                    {"date": "2026-03-30", "note": "Email list growing 15% week over week"}
                ]
            },
            "Sarah Tran": {
                "email": "sarah@example.com",
                "package": "Make It Rain - Thiết Kế Offer",
                "start_date": "2026-02-01",
                "sessions_completed": 5,
                "sessions_total": 8,
                "revenue_target": 30000,
                "revenue_current": 22000,
                "goals": [
                    {"goal": "Define signature offer", "status": "Completed", "completion": 100},
                    {"goal": "Create pricing structure", "status": "Completed", "completion": 100},
                    {"goal": "Design landing page", "status": "In Progress", "completion": 80},
                    {"goal": "Launch beta program", "status": "In Progress", "completion": 40},
                    {"goal": "Get 5 testimonials", "status": "Not Started", "completion": 0}
                ],
                "metrics": {
                    "Client Satisfaction": 9.5,
                    "Goal Achievement": 64,
                    "Session Attendance": 100,
                    "Action Item Completion": 85,
                    "ROI": 150
                },
                "notes": [
                    {"date": "2026-03-05", "note": "Offer positioning is crystal clear now"},
                    {"date": "2026-03-20", "note": "Landing page design 80% complete"},
                    {"date": "2026-04-01", "note": "Ready to launch beta next week"}
                ]
            },
            "Michael Le": {
                "email": "michael@example.com",
                "package": "Virtual COO 12-month",
                "start_date": "2025-10-01",
                "sessions_completed": 20,
                "sessions_total": 48,
                "revenue_target": 120000,
                "revenue_current": 95000,
                "goals": [
                    {"goal": "Scale to 10-person team", "status": "In Progress", "completion": 70},
                    {"goal": "Build SOP library", "status": "Completed", "completion": 100},
                    {"goal": "Implement project management system", "status": "Completed", "completion": 100},
                    {"goal": "Create leadership development program", "status": "In Progress", "completion": 60},
                    {"goal": "Achieve $100K MRR", "status": "In Progress", "completion": 79}
                ],
                "metrics": {
                    "Client Satisfaction": 9.8,
                    "Goal Achievement": 82,
                    "Session Attendance": 95,
                    "Action Item Completion": 90,
                    "ROI": 250
                },
                "notes": [
                    {"date": "2026-03-10", "note": "Team growing strong, culture intact"},
                    {"date": "2026-03-25", "note": "SOPs have transformed operations"},
                    {"date": "2026-04-05", "note": "On track for $100K MRR this month"}
                ]
            }
        }
        
        if client_name:
            return {client_name: sample_data.get(client_name, {})}
        return sample_data
    
    def calculate_metrics(self, client_data):
        """Calculate key metrics and KPIs"""
        metrics = {
            "completion_rate": (client_data["sessions_completed"] / client_data["sessions_total"]) * 100,
            "revenue_achievement": (client_data["revenue_current"] / client_data["revenue_target"]) * 100,
            "goals_completed": sum(1 for g in client_data["goals"] if g["status"] == "Completed"),
            "goals_total": len(client_data["goals"]),
            "avg_goal_completion": sum(g["completion"] for g in client_data["goals"]) / len(client_data["goals"])
        }
        return metrics
    
    def generate_report(self, client_name, report_period="Monthly"):
        """
        Generate complete Excel report for a client
        """
        print(f"\n📊 Generating report for: {client_name}")
        
        # Load data
        client_data = self.load_client_data(client_name)[client_name]
        metrics = self.calculate_metrics(client_data)
        
        # Create Excel file
        report_filename = f"{self.output_dir}/{client_name.replace(' ', '_')}_Progress_Report_{datetime.now().strftime('%Y%m%d')}.xlsx"
        workbook = xlsxwriter.Workbook(report_filename)
        
        # Add worksheets
        ws_summary = workbook.add_worksheet('Executive Summary')
        ws_goals = workbook.add_worksheet('Goals Progress')
        ws_metrics = workbook.add_worksheet('Metrics Dashboard')
        ws_notes = workbook.add_worksheet('Session Notes')
        
        # Formats
        title_fmt = workbook.add_format({
            'bold': True, 'font_size': 18, 'align': 'center',
            'bg_color': '#1F4E78', 'font_color': 'white'
        })
        
        header_fmt = workbook.add_format({
            'bold': True, 'bg_color': '#4472C4', 'font_color': 'white',
            'align': 'center', 'border': 1
        })
        
        metric_label_fmt = workbook.add_format({
            'bold': True, 'font_size': 12, 'align': 'right'
        })
        
        metric_value_fmt = workbook.add_format({
            'font_size': 14, 'bold': True, 'font_color': '#70AD47'
        })
        
        percentage_fmt = workbook.add_format({
            'num_format': '0"%"', 'font_size': 14, 'bold': True
        })
        
        # ==========================================
        # EXECUTIVE SUMMARY SHEET
        # ==========================================
        ws_summary.set_column('A:A', 25)
        ws_summary.set_column('B:B', 20)
        
        # Title
        ws_summary.merge_range('A1:B1', f'THE VAULTS - Client Progress Report', title_fmt)
        ws_summary.set_row(0, 30)
        
        # Client Info
        row = 3
        ws_summary.write(f'A{row}', 'Client Name:', metric_label_fmt)
        ws_summary.write(f'B{row}', client_name, metric_value_fmt)
        row += 1
        
        ws_summary.write(f'A{row}', 'Package:', metric_label_fmt)
        ws_summary.write(f'B{row}', client_data['package'])
        row += 1
        
        ws_summary.write(f'A{row}', 'Report Period:', metric_label_fmt)
        ws_summary.write(f'B{row}', report_period)
        row += 1
        
        ws_summary.write(f'A{row}', 'Report Date:', metric_label_fmt)
        ws_summary.write(f'B{row}', datetime.now().strftime('%Y-%m-%d'))
        row += 2
        
        # Key Metrics
        ws_summary.write(f'A{row}', 'KEY METRICS', header_fmt)
        ws_summary.write(f'B{row}', '', header_fmt)
        row += 1
        
        ws_summary.write(f'A{row}', 'Sessions Completed:', metric_label_fmt)
        ws_summary.write(f'B{row}', f"{client_data['sessions_completed']}/{client_data['sessions_total']}")
        row += 1
        
        ws_summary.write(f'A{row}', 'Session Completion Rate:', metric_label_fmt)
        ws_summary.write(f'B{row}', metrics['completion_rate']/100, percentage_fmt)
        row += 1
        
        ws_summary.write(f'A{row}', 'Revenue Progress:', metric_label_fmt)
        ws_summary.write(f'B{row}', f"${client_data['revenue_current']:,} / ${client_data['revenue_target']:,}")
        row += 1
        
        ws_summary.write(f'A{row}', 'Revenue Achievement:', metric_label_fmt)
        ws_summary.write(f'B{row}', metrics['revenue_achievement']/100, percentage_fmt)
        row += 1
        
        ws_summary.write(f'A{row}', 'Goals Completed:', metric_label_fmt)
        ws_summary.write(f'B{row}', f"{metrics['goals_completed']}/{metrics['goals_total']}")
        row += 1
        
        ws_summary.write(f'A{row}', 'Avg Goal Completion:', metric_label_fmt)
        ws_summary.write(f'B{row}', metrics['avg_goal_completion']/100, percentage_fmt)
        row += 2
        
        # Overall Metrics
        ws_summary.write(f'A{row}', 'CLIENT SATISFACTION', header_fmt)
        ws_summary.write(f'B{row}', '', header_fmt)
        row += 1
        
        for metric_name, value in client_data['metrics'].items():
            ws_summary.write(f'A{row}', f'{metric_name}:', metric_label_fmt)
            if metric_name == "ROI":
                ws_summary.write(f'B{row}', f'{value}%', metric_value_fmt)
            else:
                ws_summary.write(f'B{row}', f'{value}{"%" if value <= 100 else ""}/10' if value <= 10 else f'{value}%')
            row += 1
        
        # ==========================================
        # GOALS PROGRESS SHEET
        # ==========================================
        ws_goals.set_column('A:A', 35)
        ws_goals.set_column('B:B', 15)
        ws_goals.set_column('C:C', 15)
        
        # Title
        ws_goals.merge_range('A1:C1', 'Goals Progress Tracking', title_fmt)
        ws_goals.set_row(0, 30)
        
        # Headers
        ws_goals.write('A3', 'Goal', header_fmt)
        ws_goals.write('B3', 'Status', header_fmt)
        ws_goals.write('C3', 'Completion %', header_fmt)
        
        # Goals data
        row = 4
        for goal in client_data['goals']:
            ws_goals.write(f'A{row}', goal['goal'])
            
            # Status with color
            status_fmt = workbook.add_format({
                'bg_color': '#70AD47' if goal['status'] == 'Completed' else 
                           '#FFC000' if goal['status'] == 'In Progress' else '#D9D9D9',
                'align': 'center', 'border': 1
            })
            ws_goals.write(f'B{row}', goal['status'], status_fmt)
            ws_goals.write(f'C{row}', goal['completion']/100, percentage_fmt)
            row += 1
        
        # Add progress bar chart
        chart = workbook.add_chart({'type': 'bar'})
        chart.add_series({
            'name': 'Goal Progress',
            'categories': f'=\'Goals Progress\'!$A$4:$A${row-1}',
            'values': f'=\'Goals Progress\'!$C$4:$C${row-1}',
            'fill': {'color': '#4472C4'},
            'data_labels': {'value': True, 'num_format': '0"%"'}
        })
        chart.set_title({'name': 'Goals Completion Progress'})
        chart.set_x_axis({'name': 'Completion %', 'min': 0, 'max': 1})
        chart.set_size({'width': 600, 'height': 400})
        ws_goals.insert_chart('E4', chart)
        
        # ==========================================
        # METRICS DASHBOARD SHEET
        # ==========================================
        ws_metrics.merge_range('A1:E1', 'Performance Metrics Dashboard', title_fmt)
        ws_metrics.set_row(0, 30)
        
        # Prepare data for radar chart
        metric_names = list(client_data['metrics'].keys())
        metric_values = [client_data['metrics'][m]/10 if client_data['metrics'][m] <= 10 else client_data['metrics'][m]/100 for m in metric_names]
        
        # Write data
        ws_metrics.write('A3', 'Metric', header_fmt)
        ws_metrics.write('B3', 'Score', header_fmt)
        
        for i, (name, value) in enumerate(zip(metric_names, metric_values), start=4):
            ws_metrics.write(f'A{i}', name)
            ws_metrics.write(f'B{i}', value)
        
        # Add radar chart
        radar_chart = workbook.add_chart({'type': 'radar'})
        radar_chart.add_series({
            'name': 'Performance',
            'categories': f'=\'Metrics Dashboard\'!$A$4:$A${3+len(metric_names)}',
            'values': f'=\'Metrics Dashboard\'!$B$4:$B${3+len(metric_names)}',
            'fill': {'color': '#4472C4', 'transparency': 50},
            'line': {'color': '#4472C4', 'width': 2}
        })
        radar_chart.set_title({'name': 'Client Performance Radar'})
        radar_chart.set_size({'width': 500, 'height': 500})
        ws_metrics.insert_chart('D3', radar_chart)
        
        # ==========================================
        # SESSION NOTES SHEET
        # ==========================================
        ws_notes.set_column('A:A', 15)
        ws_notes.set_column('B:B', 80)
        
        ws_notes.merge_range('A1:B1', 'Recent Session Notes', title_fmt)
        ws_notes.set_row(0, 30)
        
        ws_notes.write('A3', 'Date', header_fmt)
        ws_notes.write('B3', 'Notes', header_fmt)
        
        row = 4
        for note in client_data['notes']:
            ws_notes.write(f'A{row}', note['date'])
            ws_notes.write(f'B{row}', note['note'])
            row += 1
        
        # Close workbook
        workbook.close()
        
        print(f"✅ Report generated: {report_filename}")
        return report_filename
    
    def batch_generate_reports(self):
        """Generate reports for all clients"""
        print("\n" + "="*70)
        print("🚀 CLIENT PROGRESS REPORT GENERATOR")
        print("="*70)
        
        all_clients = self.load_client_data()
        report_files = []
        
        for client_name in all_clients.keys():
            report_file = self.generate_report(client_name)
            report_files.append(report_file)
        
        print("\n" + "="*70)
        print(f"✅ BATCH COMPLETE: {len(report_files)} reports generated")
        print("="*70)
        print("\n📁 Reports saved to:", self.output_dir)
        
        return report_files

def main():
    """Main execution function"""
    generator = ClientReportGenerator()
    
    # Generate reports for all clients
    reports = generator.batch_generate_reports()
    
    print("\n📊 Generated Reports:")
    for report in reports:
        print(f"   - {os.path.basename(report)}")
    
    print("\n💡 Next steps:")
    print("   1. Review reports in outputs folder")
    print("   2. Customize for specific clients")
    print("   3. Integrate with Notion API for live data")
    print("   4. Add email automation")

if __name__ == "__main__":
    main()
