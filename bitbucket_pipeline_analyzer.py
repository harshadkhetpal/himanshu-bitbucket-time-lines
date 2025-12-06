#!/usr/bin/env python3
"""
Bitbucket Pipeline Analyzer
Fetches all pipeline details from Bitbucket workspace and generates comprehensive reports.
"""

import requests
import json
import pandas as pd
from datetime import datetime, timedelta
import time
from typing import List, Dict, Optional
import base64
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

# Configuration - Can be overridden by environment variables
USERNAME = os.getenv("BITBUCKET_USERNAME", "Raj9716")
APP_PASSWORD = os.getenv("BITBUCKET_APP_PASSWORD", "ATBBYNvzeCtaCLW27sDc3Ha734pk0597D109")
WORKSPACE = os.getenv("BITBUCKET_WORKSPACE", "kreatetech")

# Bitbucket API base URL
BITBUCKET_API_BASE = "https://api.bitbucket.org/2.0"

class BitbucketPipelineAnalyzer:
    def __init__(self, username: str, app_password: str, workspace: str):
        self.username = username
        self.app_password = app_password
        self.workspace = workspace
        self.auth = (username, app_password)
        self.headers = {
            'Accept': 'application/json',
            'Content-Type': 'application/json'
        }
        self.all_pipelines = []
        self.repositories = []
        
    def make_request(self, url: str, params: Optional[Dict] = None) -> Dict:
        """Make authenticated request to Bitbucket API"""
        try:
            response = requests.get(url, auth=self.auth, headers=self.headers, params=params)
            response.raise_for_status()
            return response.json()
        except requests.exceptions.RequestException as e:
            print(f"Error making request to {url}: {e}")
            return {}
    
    def get_all_repositories(self) -> List[Dict]:
        """Fetch all repositories in the workspace"""
        print(f"Fetching repositories from workspace: {self.workspace}")
        repos = []
        url = f"{BITBUCKET_API_BASE}/repositories/{self.workspace}"
        page = 1
        
        while True:
            params = {'page': page, 'pagelen': 100}
            data = self.make_request(url, params)
            
            if not data or 'values' not in data:
                break
                
            repos.extend(data['values'])
            print(f"  Found {len(repos)} repositories so far...")
            
            if 'next' not in data:
                break
            page += 1
            time.sleep(0.5)  # Rate limiting
        
        self.repositories = repos
        print(f"Total repositories found: {len(repos)}")
        return repos
    
    def get_pipelines_for_repo(self, repo_slug: str) -> List[Dict]:
        """Fetch all pipelines for a specific repository"""
        pipelines = []
        url = f"{BITBUCKET_API_BASE}/repositories/{self.workspace}/{repo_slug}/pipelines/"
        page = 1
        
        while True:
            params = {'page': page, 'pagelen': 50, 'sort': '-created_on'}
            data = self.make_request(url, params)
            
            if not data or 'values' not in data:
                break
            
            for pipeline in data['values']:
                pipeline['repo_slug'] = repo_slug
                pipelines.append(pipeline)
            
            if 'next' not in data:
                break
            page += 1
            time.sleep(0.5)  # Rate limiting
        
        return pipelines
    
    def get_pipeline_details(self, repo_slug: str, pipeline_uuid: str) -> Dict:
        """Get detailed information about a specific pipeline"""
        url = f"{BITBUCKET_API_BASE}/repositories/{self.workspace}/{repo_slug}/pipelines/{pipeline_uuid}"
        return self.make_request(url)
    
    def get_pipeline_steps(self, repo_slug: str, pipeline_uuid: str) -> List[Dict]:
        """Get steps for a specific pipeline"""
        url = f"{BITBUCKET_API_BASE}/repositories/{self.workspace}/{repo_slug}/pipelines/{pipeline_uuid}/steps/"
        data = self.make_request(url)
        return data.get('values', []) if data else []
    
    def fetch_all_pipelines(self, limit_repos: Optional[int] = None) -> List[Dict]:
        """Fetch pipelines from all repositories"""
        repos = self.get_all_repositories()
        
        if limit_repos:
            repos = repos[:limit_repos]
        
        all_pipelines = []
        
        for idx, repo in enumerate(repos, 1):
            repo_slug = repo['slug']
            repo_name = repo.get('name', repo_slug)
            print(f"\n[{idx}/{len(repos)}] Fetching pipelines for: {repo_name} ({repo_slug})")
            
            pipelines = self.get_pipelines_for_repo(repo_slug)
            print(f"  Found {len(pipelines)} pipelines")
            
            # Enrich pipeline data with additional details
            for pipeline in pipelines:
                pipeline_uuid = pipeline.get('uuid', '').replace('{', '').replace('}', '')
                if pipeline_uuid:
                    # Get detailed pipeline info
                    details = self.get_pipeline_details(repo_slug, pipeline_uuid)
                    if details:
                        pipeline.update(details)
                    
                    # Get pipeline steps
                    steps = self.get_pipeline_steps(repo_slug, pipeline_uuid)
                    pipeline['steps'] = steps
                    pipeline['step_count'] = len(steps)
                
                # Add repository info
                pipeline['repo_name'] = repo_name
                pipeline['repo_full_name'] = repo.get('full_name', '')
                pipeline['repo_is_private'] = repo.get('is_private', False)
            
            all_pipelines.extend(pipelines)
            time.sleep(1)  # Rate limiting between repos
        
        self.all_pipelines = all_pipelines
        print(f"\nTotal pipelines fetched: {len(all_pipelines)}")
        return all_pipelines
    
    def calculate_duration(self, pipeline: Dict) -> Optional[float]:
        """Calculate pipeline duration in seconds"""
        created_on = pipeline.get('created_on')
        completed_on = pipeline.get('completed_on')
        
        if not created_on or not completed_on:
            return None
        
        try:
            created = datetime.fromisoformat(created_on.replace('Z', '+00:00'))
            completed = datetime.fromisoformat(completed_on.replace('Z', '+00:00'))
            duration = (completed - created).total_seconds()
            return duration
        except Exception as e:
            print(f"Error calculating duration: {e}")
            return None
    
    def format_duration(self, seconds: Optional[float]) -> str:
        """Format duration in human-readable format"""
        if seconds is None:
            return "N/A"
        
        hours = int(seconds // 3600)
        minutes = int((seconds % 3600) // 60)
        secs = int(seconds % 60)
        
        if hours > 0:
            return f"{hours}h {minutes}m {secs}s"
        elif minutes > 0:
            return f"{minutes}m {secs}s"
        else:
            return f"{secs}s"
    
    def extract_pipeline_data(self) -> pd.DataFrame:
        """Extract and structure pipeline data into DataFrame"""
        rows = []
        
        for pipeline in self.all_pipelines:
            # Basic info
            uuid = pipeline.get('uuid', '').replace('{', '').replace('}', '')
            build_number = pipeline.get('build_number', 'N/A')
            state = pipeline.get('state', {}).get('name', 'UNKNOWN')
            result = pipeline.get('state', {}).get('result', {}).get('name', 'UNKNOWN')
            
            # Timing
            created_on = pipeline.get('created_on', '')
            completed_on = pipeline.get('completed_on', '')
            started_on = pipeline.get('created_on', '')  # Fallback
            
            # Duration
            duration_seconds = self.calculate_duration(pipeline)
            duration_formatted = self.format_duration(duration_seconds)
            
            # Who ran it
            creator = pipeline.get('creator', {})
            creator_name = creator.get('display_name', 'Unknown')
            creator_username = creator.get('username', 'Unknown')
            creator_uuid = creator.get('uuid', '')
            
            # Trigger info
            trigger = pipeline.get('trigger', {})
            trigger_type = trigger.get('type', {}).get('name', 'UNKNOWN')
            
            # Target info
            target = pipeline.get('target', {})
            target_type = target.get('ref_type', 'UNKNOWN')
            target_name = target.get('ref_name', 'N/A')
            commit_hash = target.get('commit', {}).get('hash', 'N/A')[:8] if target.get('commit') else 'N/A'
            
            # Repository info
            repo_name = pipeline.get('repo_name', 'N/A')
            repo_slug = pipeline.get('repo_slug', 'N/A')
            repo_full_name = pipeline.get('repo_full_name', 'N/A')
            
            # Steps info
            steps = pipeline.get('steps', [])
            step_count = len(steps)
            
            # Parse dates
            try:
                created_dt = datetime.fromisoformat(created_on.replace('Z', '+00:00')) if created_on else None
                completed_dt = datetime.fromisoformat(completed_on.replace('Z', '+00:00')) if completed_on else None
            except:
                created_dt = None
                completed_dt = None
            
            row = {
                'Pipeline UUID': uuid,
                'Build Number': build_number,
                'Repository': repo_name,
                'Repository Slug': repo_slug,
                'Repository Full Name': repo_full_name,
                'State': state,
                'Result': result,
                'Created On': created_dt,
                'Completed On': completed_dt,
                'Duration (seconds)': duration_seconds,
                'Duration (formatted)': duration_formatted,
                'Triggered By': creator_name,
                'Triggered By Username': creator_username,
                'Trigger Type': trigger_type,
                'Target Type': target_type,
                'Target Name': target_name,
                'Commit Hash': commit_hash,
                'Step Count': step_count,
                'Created Date': created_dt.date() if created_dt else None,
                'Created Time': created_dt.time() if created_dt else None,
            }
            
            rows.append(row)
        
        df = pd.DataFrame(rows)
        return df
    
    def create_excel_report(self, df: pd.DataFrame, filename: str = 'bitbucket_pipelines_report.xlsx'):
        """Create formatted Excel report"""
        print(f"\nCreating Excel report: {filename}")
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Pipeline Details"
        
        # Define styles
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Write headers
        headers = list(df.columns)
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        
        # Write data
        for row_idx, row_data in enumerate(df.itertuples(index=False), 2):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = border
                
                # Format date/time columns
                if isinstance(value, datetime):
                    cell.number_format = 'YYYY-MM-DD HH:MM:SS'
                elif isinstance(value, pd.Timestamp):
                    cell.value = value.to_pydatetime()
                    cell.number_format = 'YYYY-MM-DD HH:MM:SS'
        
        # Auto-adjust column widths
        for col_idx, header in enumerate(headers, 1):
            max_length = len(str(header))
            for row_idx in range(2, len(df) + 2):
                cell_value = ws.cell(row=row_idx, column=col_idx).value
                if cell_value:
                    max_length = max(max_length, len(str(cell_value)))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_length + 2, 50)
        
        # Freeze header row
        ws.freeze_panes = 'A2'
        
        # Create summary sheet
        self.create_summary_sheet(wb, df)
        
        # Create statistics sheet
        self.create_statistics_sheet(wb, df)
        
        wb.save(filename)
        print(f"Excel report saved: {filename}")
    
    def create_summary_sheet(self, wb: Workbook, df: pd.DataFrame):
        """Create summary sheet"""
        ws = wb.create_sheet("Summary")
        
        # Summary statistics
        total_pipelines = len(df)
        successful = len(df[df['Result'] == 'SUCCESSFUL'])
        failed = len(df[df['Result'] == 'FAILED'])
        stopped = len(df[df['Result'] == 'STOPPED'])
        in_progress = len(df[df['State'] == 'IN_PROGRESS'])
        
        avg_duration = df['Duration (seconds)'].mean() if not df['Duration (seconds)'].isna().all() else 0
        max_duration = df['Duration (seconds)'].max() if not df['Duration (seconds)'].isna().all() else 0
        min_duration = df['Duration (seconds)'].min() if not df['Duration (seconds)'].isna().all() else 0
        
        summary_data = [
            ['Metric', 'Value'],
            ['Total Pipelines', total_pipelines],
            ['Successful', successful],
            ['Failed', failed],
            ['Stopped', stopped],
            ['In Progress', in_progress],
            ['Success Rate', f"{(successful/total_pipelines*100):.2f}%" if total_pipelines > 0 else "0%"],
            ['Average Duration', self.format_duration(avg_duration)],
            ['Max Duration', self.format_duration(max_duration)],
            ['Min Duration', self.format_duration(min_duration)],
            ['', ''],
            ['Top 10 Users by Pipeline Count', ''],
        ]
        
        # Top users
        top_users = df['Triggered By'].value_counts().head(10)
        for user, count in top_users.items():
            summary_data.append([user, count])
        
        summary_data.extend([
            ['', ''],
            ['Top 10 Repositories by Pipeline Count', ''],
        ])
        
        # Top repositories
        top_repos = df['Repository'].value_counts().head(10)
        for repo, count in top_repos.items():
            summary_data.append([repo, count])
        
        # Write summary data
        for row_idx, row_data in enumerate(summary_data, 1):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                if row_idx == 1:
                    cell.font = Font(bold=True)
        
        # Auto-adjust column widths
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 20
    
    def create_statistics_sheet(self, wb: Workbook, df: pd.DataFrame):
        """Create statistics sheet with detailed analysis"""
        ws = wb.create_sheet("Statistics")
        
        stats_data = []
        
        # By Result
        stats_data.append(['Pipeline Results', ''])
        result_counts = df['Result'].value_counts()
        for result, count in result_counts.items():
            stats_data.append([result, count])
        
        stats_data.append(['', ''])
        
        # By State
        stats_data.append(['Pipeline States', ''])
        state_counts = df['State'].value_counts()
        for state, count in state_counts.items():
            stats_data.append([state, count])
        
        stats_data.append(['', ''])
        
        # By Trigger Type
        stats_data.append(['Trigger Types', ''])
        trigger_counts = df['Trigger Type'].value_counts()
        for trigger, count in trigger_counts.items():
            stats_data.append([trigger, count])
        
        stats_data.append(['', ''])
        
        # Duration Statistics
        if not df['Duration (seconds)'].isna().all():
            durations = df['Duration (seconds)'].dropna()
            stats_data.append(['Duration Statistics (seconds)', ''])
            stats_data.append(['Mean', durations.mean()])
            stats_data.append(['Median', durations.median()])
            stats_data.append(['Std Dev', durations.std()])
            stats_data.append(['Min', durations.min()])
            stats_data.append(['Max', durations.max()])
        
        # Write statistics
        for row_idx, row_data in enumerate(stats_data, 1):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                if isinstance(value, str) and value.endswith(':'):
                    cell.font = Font(bold=True)
        
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 20
    
    def generate_text_report(self, df: pd.DataFrame, filename: str = 'bitbucket_pipelines_report.txt'):
        """Generate text summary report"""
        print(f"\nGenerating text report: {filename}")
        
        report_lines = []
        report_lines.append("=" * 80)
        report_lines.append("BITBUCKET PIPELINE ANALYSIS REPORT")
        report_lines.append("=" * 80)
        report_lines.append(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        report_lines.append(f"Workspace: {self.workspace}")
        report_lines.append("")
        
        # Summary Statistics
        total_pipelines = len(df)
        successful = len(df[df['Result'] == 'SUCCESSFUL'])
        failed = len(df[df['Result'] == 'FAILED'])
        stopped = len(df[df['Result'] == 'STOPPED'])
        in_progress = len(df[df['State'] == 'IN_PROGRESS'])
        
        report_lines.append("SUMMARY STATISTICS")
        report_lines.append("-" * 80)
        report_lines.append(f"Total Pipelines: {total_pipelines}")
        report_lines.append(f"  Successful: {successful} ({(successful/total_pipelines*100):.2f}%)")
        report_lines.append(f"  Failed: {failed} ({(failed/total_pipelines*100):.2f}%)")
        report_lines.append(f"  Stopped: {stopped} ({(stopped/total_pipelines*100):.2f}%)")
        report_lines.append(f"  In Progress: {in_progress}")
        report_lines.append("")
        
        # Duration Statistics
        if not df['Duration (seconds)'].isna().all():
            durations = df['Duration (seconds)'].dropna()
            avg_duration = durations.mean()
            max_duration = durations.max()
            min_duration = durations.min()
            
            report_lines.append("DURATION STATISTICS")
            report_lines.append("-" * 80)
            report_lines.append(f"Average Duration: {self.format_duration(avg_duration)}")
            report_lines.append(f"Maximum Duration: {self.format_duration(max_duration)}")
            report_lines.append(f"Minimum Duration: {self.format_duration(min_duration)}")
            report_lines.append("")
        
        # Top Users
        report_lines.append("TOP 10 USERS BY PIPELINE COUNT")
        report_lines.append("-" * 80)
        top_users = df['Triggered By'].value_counts().head(10)
        for idx, (user, count) in enumerate(top_users.items(), 1):
            report_lines.append(f"{idx:2d}. {user}: {count} pipelines")
        report_lines.append("")
        
        # Top Repositories
        report_lines.append("TOP 10 REPOSITORIES BY PIPELINE COUNT")
        report_lines.append("-" * 80)
        top_repos = df['Repository'].value_counts().head(10)
        for idx, (repo, count) in enumerate(top_repos.items(), 1):
            report_lines.append(f"{idx:2d}. {repo}: {count} pipelines")
        report_lines.append("")
        
        # Recommendations
        report_lines.append("RECOMMENDATIONS")
        report_lines.append("-" * 80)
        
        recommendations = []
        
        if failed > 0:
            fail_rate = (failed / total_pipelines) * 100
            if fail_rate > 10:
                recommendations.append(f"High failure rate ({fail_rate:.2f}%). Review failed pipelines to identify common issues.")
        
        if not df['Duration (seconds)'].isna().all():
            durations = df['Duration (seconds)'].dropna()
            if durations.max() > 3600:  # More than 1 hour
                recommendations.append("Some pipelines take over 1 hour. Consider optimizing build steps.")
        
        # Check for pipelines without completion time
        incomplete = df[df['Completed On'].isna()]
        if len(incomplete) > 0:
            recommendations.append(f"{len(incomplete)} pipelines are missing completion time. These may be stuck or still running.")
        
        # Check repository distribution
        repo_counts = df['Repository'].value_counts()
        if len(repo_counts) > 0:
            most_active = repo_counts.max()
            least_active = repo_counts.min()
            if most_active / least_active > 10:
                recommendations.append("Pipeline activity is unevenly distributed across repositories. Consider reviewing less active repos.")
        
        if recommendations:
            for idx, rec in enumerate(recommendations, 1):
                report_lines.append(f"{idx}. {rec}")
        else:
            report_lines.append("No specific recommendations at this time.")
        
        report_lines.append("")
        report_lines.append("=" * 80)
        
        with open(filename, 'w') as f:
            f.write('\n'.join(report_lines))
        
        print(f"Text report saved: {filename}")
        print('\n'.join(report_lines))
    
    def run(self, limit_repos: Optional[int] = None):
        """Main execution method"""
        print("=" * 80)
        print("Bitbucket Pipeline Analyzer")
        print("=" * 80)
        
        # Fetch all pipelines
        self.fetch_all_pipelines(limit_repos=limit_repos)
        
        if not self.all_pipelines:
            print("No pipelines found. Exiting.")
            return
        
        # Extract data to DataFrame
        print("\nProcessing pipeline data...")
        df = self.extract_pipeline_data()
        
        # Create Excel report
        self.create_excel_report(df)
        
        # Generate text report
        self.generate_text_report(df)
        
        print("\n" + "=" * 80)
        print("Analysis Complete!")
        print("=" * 80)


def main():
    analyzer = BitbucketPipelineAnalyzer(USERNAME, APP_PASSWORD, WORKSPACE)
    
    # Run analysis (set limit_repos to None to process all repos, or a number to limit)
    analyzer.run(limit_repos=None)


if __name__ == "__main__":
    main()

