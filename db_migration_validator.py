#!/usr/bin/env python3
"""
DB Sync Validator - Automated Oracle Database Comparison Tool
============================================================

Automated validation toolkit for Oracle database migration.
Runs all validation queries automatically and generates comprehensive HTML reports.

Part of the DB Sync Validator suite - Perfect for CI/CD integration.

Requirements:
    pip install oracledb PyYAML

Usage:
    # Run all validations automatically
    python3 db_migration_validator.py --config config.yaml
    
    # Specify custom output file
    python3 db_migration_validator.py --config config.yaml --output report.html

Features:
    - Fully automated execution (no prompts)
    - Comprehensive HTML reports
    - 10+ validation checks
    - CI/CD integration ready
    - Beautiful visualization

Author: DB Sync Validator Contributors
License: MIT
GitHub: https://github.com/yourusername/db-sync-validator
"""

import argparse
import oracledb
import yaml
import json
from datetime import datetime
from typing import Dict, List, Tuple, Any
import sys
import traceback
from pathlib import Path


class DatabaseConnection:
    """Manages Oracle database connections"""
    
    def __init__(self, host: str, port: int, service_name: str, username: str, password: str):
        self.host = host
        self.port = port
        self.service_name = service_name
        self.username = username
        self.password = password
        self.connection = None
        
    def connect(self):
        """Establish database connection"""
        try:
            # Use Thin mode (no Oracle Client needed) or Thick mode
            # dsn format: host:port/service_name
            dsn = f"{self.host}:{self.port}/{self.service_name}"
            self.connection = oracledb.connect(
                user=self.username, 
                password=self.password, 
                dsn=dsn
            )
            print(f"✓ Connected to {self.host}:{self.port}/{self.service_name}")
            return True
        except Exception as e:
            print(f"✗ Connection failed to {self.host}: {str(e)}")
            return False
    
    def execute_query(self, query: str) -> Tuple[List[str], List[tuple]]:
        """Execute query and return column names and rows"""
        try:
            cursor = self.connection.cursor()
            cursor.execute(query)
            
            # Get column names
            columns = [desc[0] for desc in cursor.description] if cursor.description else []
            
            # Fetch all rows
            rows = cursor.fetchall()
            cursor.close()
            
            return columns, rows
        except Exception as e:
            print(f"✗ Query execution failed: {str(e)[:200]}")
            return [], []
    
    def close(self):
        """Close database connection"""
        if self.connection:
            self.connection.close()
            print(f"✓ Disconnected from {self.host}")


class ValidationCheck:
    """Represents a single validation check"""
    
    def __init__(self, name: str, description: str, query: str, check_type: str = "exact_match"):
        self.name = name
        self.description = description
        self.query = query
        self.check_type = check_type  # exact_match, count_match, threshold
        self.source_result = None
        self.target_result = None
        self.status = None
        self.details = None


class MigrationValidator:
    """Main validation orchestrator"""
    
    def __init__(self, config: Dict):
        self.config = config
        self.source_db = None
        self.target_db = None
        self.checks = []
        self.results = []
        
    def initialize_connections(self) -> bool:
        """Initialize database connections"""
        print("\n" + "="*60)
        print("INITIALIZING DATABASE CONNECTIONS")
        print("="*60)
        
        # Connect to source
        src_cfg = self.config['source_database']
        self.source_db = DatabaseConnection(
            src_cfg['host'], src_cfg['port'], src_cfg['service_name'],
            src_cfg['username'], src_cfg['password']
        )
        
        if not self.source_db.connect():
            return False
        
        # Connect to target
        tgt_cfg = self.config['target_database']
        self.target_db = DatabaseConnection(
            tgt_cfg['host'], tgt_cfg['port'], tgt_cfg['service_name'],
            tgt_cfg['username'], tgt_cfg['password']
        )
        
        if not self.target_db.connect():
            return False
        
        return True
    
    def load_validation_checks(self):
        """Load validation checks from configuration"""
        print("\n" + "="*60)
        print("LOADING VALIDATION CHECKS")
        print("="*60)
        
        schemas = self.config['schemas']
        schema_list = "','".join(schemas)
        
        # 1. Row Count Check
        self.checks.append(ValidationCheck(
            name="Row Count Comparison",
            description="Compare row counts for all tables",
            query=f"""
                SELECT owner || '.' || table_name AS table_name, 
                       COUNT(*) AS row_count
                FROM (
                    SELECT '{schemas[0]}' AS owner FROM DUAL
                )
                CROSS JOIN (
                    SELECT table_name FROM dba_tables 
                    WHERE owner IN ('{schema_list}')
                )
                JOIN dba_tables t ON t.owner IN ('{schema_list}')
                WHERE t.table_name NOT LIKE '%TEMP%'
                GROUP BY owner, table_name
                ORDER BY owner, table_name
            """,
            check_type="count_match"
        ))
        
        # 2. Object Count Check
        self.checks.append(ValidationCheck(
            name="Database Object Inventory",
            description="Compare object counts by type",
            query=f"""
                SELECT owner, object_type, COUNT(*) AS object_count,
                       SUM(CASE WHEN status = 'VALID' THEN 1 ELSE 0 END) AS valid_count,
                       SUM(CASE WHEN status = 'INVALID' THEN 1 ELSE 0 END) AS invalid_count
                FROM dba_objects
                WHERE owner IN ('{schema_list}')
                GROUP BY owner, object_type
                ORDER BY owner, object_type
            """,
            check_type="exact_match"
        ))
        
        # 3. Invalid Objects Check
        self.checks.append(ValidationCheck(
            name="Invalid Objects",
            description="List any invalid database objects",
            query=f"""
                SELECT owner, object_type, object_name, status
                FROM dba_objects
                WHERE owner IN ('{schema_list}')
                  AND status = 'INVALID'
                ORDER BY owner, object_type, object_name
            """,
            check_type="exact_match"
        ))
        
        # 4. Primary Key Check
        self.checks.append(ValidationCheck(
            name="Primary Key Constraints",
            description="Compare primary key constraints",
            query=f"""
                SELECT owner, table_name, constraint_name, status
                FROM dba_constraints
                WHERE owner IN ('{schema_list}')
                  AND constraint_type = 'P'
                ORDER BY owner, table_name
            """,
            check_type="exact_match"
        ))
        
        # 5. Foreign Key Check
        self.checks.append(ValidationCheck(
            name="Foreign Key Constraints",
            description="Compare foreign key constraints",
            query=f"""
                SELECT c.owner, c.table_name, c.constraint_name, c.status,
                       r.owner AS ref_owner, r.table_name AS ref_table
                FROM dba_constraints c
                LEFT JOIN dba_constraints r ON c.r_constraint_name = r.constraint_name 
                                            AND c.r_owner = r.owner
                WHERE c.owner IN ('{schema_list}')
                  AND c.constraint_type = 'R'
                ORDER BY c.owner, c.table_name, c.constraint_name
            """,
            check_type="exact_match"
        ))
        
        # 6. Index Check
        self.checks.append(ValidationCheck(
            name="Index Inventory",
            description="Compare indexes",
            query=f"""
                SELECT owner, table_name, index_name, index_type, uniqueness, status
                FROM dba_indexes
                WHERE owner IN ('{schema_list}')
                ORDER BY owner, table_name, index_name
            """,
            check_type="exact_match"
        ))
        
        # 7. Sequence Check
        self.checks.append(ValidationCheck(
            name="Sequence Definitions",
            description="Compare sequence definitions (not current values)",
            query=f"""
                SELECT sequence_owner, sequence_name, increment_by, 
                       min_value, max_value, cache_size, cycle_flag
                FROM dba_sequences
                WHERE sequence_owner IN ('{schema_list}')
                ORDER BY sequence_owner, sequence_name
            """,
            check_type="exact_match"
        ))
        
        # 8. Trigger Check
        self.checks.append(ValidationCheck(
            name="Trigger Inventory",
            description="Compare triggers",
            query=f"""
                SELECT owner, trigger_name, table_name, triggering_event, 
                       trigger_type, status
                FROM dba_triggers
                WHERE owner IN ('{schema_list}')
                ORDER BY owner, table_name, trigger_name
            """,
            check_type="exact_match"
        ))
        
        # 9. View Check
        self.checks.append(ValidationCheck(
            name="View Inventory",
            description="Compare views",
            query=f"""
                SELECT owner, view_name, text_length
                FROM dba_views
                WHERE owner IN ('{schema_list}')
                ORDER BY owner, view_name
            """,
            check_type="exact_match"
        ))
        
        # 10. Database Size
        self.checks.append(ValidationCheck(
            name="Schema Size",
            description="Compare total schema size",
            query=f"""
                SELECT owner, 
                       ROUND(SUM(bytes)/1024/1024/1024, 2) AS size_gb,
                       COUNT(DISTINCT segment_name) AS segment_count
                FROM dba_segments
                WHERE owner IN ('{schema_list}')
                GROUP BY owner
                ORDER BY owner
            """,
            check_type="threshold"
        ))
        
        print(f"✓ Loaded {len(self.checks)} validation checks")
    
    def run_validation(self):
        """Run all validation checks"""
        print("\n" + "="*60)
        print("RUNNING VALIDATION CHECKS")
        print("="*60)
        
        for idx, check in enumerate(self.checks, 1):
            print(f"\n[{idx}/{len(self.checks)}] {check.name}")
            print(f"    {check.description}")
            
            # Run on source
            print("    → Querying source database...")
            src_cols, src_rows = self.source_db.execute_query(check.query)
            check.source_result = {'columns': src_cols, 'rows': src_rows}
            print(f"      Found {len(src_rows)} rows")
            
            # Run on target
            print("    → Querying target database...")
            tgt_cols, tgt_rows = self.target_db.execute_query(check.query)
            check.target_result = {'columns': tgt_cols, 'rows': tgt_rows}
            print(f"      Found {len(tgt_rows)} rows")
            
            # Compare results
            self._compare_results(check)
            
            status_symbol = "✓" if check.status == "PASS" else "✗"
            print(f"    {status_symbol} Status: {check.status}")
    
    def _compare_results(self, check: ValidationCheck):
        """Compare source and target results"""
        src = check.source_result
        tgt = check.target_result
        
        # Check if queries executed successfully
        if not src['columns'] or not tgt['columns']:
            check.status = "ERROR"
            check.details = "Query execution failed on one or both databases"
            return
        
        # Check column names match
        if src['columns'] != tgt['columns']:
            check.status = "WARNING"
            check.details = "Column names differ between source and target"
            return
        
        # Compare based on check type
        if check.check_type == "exact_match":
            if src['rows'] == tgt['rows']:
                check.status = "PASS"
                check.details = f"Exact match: {len(src['rows'])} rows"
            else:
                check.status = "FAIL"
                missing_in_target = set(src['rows']) - set(tgt['rows'])
                extra_in_target = set(tgt['rows']) - set(src['rows'])
                check.details = f"Mismatch: {len(missing_in_target)} missing in target, {len(extra_in_target)} extra in target"
        
        elif check.check_type == "count_match":
            # For row counts, we need to match table names and counts
            src_dict = {row[0]: row[1] for row in src['rows']}
            tgt_dict = {row[0]: row[1] for row in tgt['rows']}
            
            all_tables = set(src_dict.keys()) | set(tgt_dict.keys())
            mismatches = []
            
            for table in all_tables:
                src_count = src_dict.get(table, 0)
                tgt_count = tgt_dict.get(table, 0)
                if src_count != tgt_count:
                    mismatches.append(f"{table}: src={src_count}, tgt={tgt_count}")
            
            if not mismatches:
                check.status = "PASS"
                check.details = f"All {len(all_tables)} tables match"
            else:
                check.status = "FAIL"
                check.details = f"{len(mismatches)} table(s) with mismatched counts: {'; '.join(mismatches[:5])}"
        
        elif check.check_type == "threshold":
            # For size comparisons, allow small variance
            if len(src['rows']) != len(tgt['rows']):
                check.status = "WARNING"
                check.details = "Different number of rows"
            else:
                # Compare sizes with 5% threshold
                src_sizes = [float(row[1]) for row in src['rows']]
                tgt_sizes = [float(row[1]) for row in tgt['rows']]
                
                all_within_threshold = all(
                    abs(s - t) / max(s, t, 0.001) <= 0.05 
                    for s, t in zip(src_sizes, tgt_sizes)
                )
                
                if all_within_threshold:
                    check.status = "PASS"
                    check.details = "Sizes match within 5% threshold"
                else:
                    check.status = "WARNING"
                    check.details = "Some size differences exceed 5% threshold"
    
    def generate_html_report(self, output_file: str):
        """Generate HTML report"""
        print("\n" + "="*60)
        print("GENERATING HTML REPORT")
        print("="*60)
        
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Count statuses
        passed = sum(1 for c in self.checks if c.status == "PASS")
        failed = sum(1 for c in self.checks if c.status == "FAIL")
        warnings = sum(1 for c in self.checks if c.status == "WARNING")
        errors = sum(1 for c in self.checks if c.status == "ERROR")
        
        html = f"""
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Database Migration Validation Report</title>
    <style>
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        
        body {{
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            padding: 20px;
            color: #333;
        }}
        
        .container {{
            max-width: 1400px;
            margin: 0 auto;
            background: white;
            border-radius: 12px;
            box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            overflow: hidden;
        }}
        
        .header {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 40px;
            text-align: center;
        }}
        
        .header h1 {{
            font-size: 32px;
            margin-bottom: 10px;
        }}
        
        .header .timestamp {{
            opacity: 0.9;
            font-size: 14px;
        }}
        
        .summary {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 20px;
            padding: 40px;
            background: #f8f9fa;
        }}
        
        .summary-card {{
            background: white;
            padding: 24px;
            border-radius: 8px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.1);
            text-align: center;
            transition: transform 0.2s;
        }}
        
        .summary-card:hover {{
            transform: translateY(-4px);
            box-shadow: 0 4px 12px rgba(0,0,0,0.15);
        }}
        
        .summary-card .number {{
            font-size: 48px;
            font-weight: bold;
            margin-bottom: 8px;
        }}
        
        .summary-card .label {{
            color: #666;
            font-size: 14px;
            text-transform: uppercase;
            letter-spacing: 1px;
        }}
        
        .summary-card.pass .number {{ color: #10b981; }}
        .summary-card.fail .number {{ color: #ef4444; }}
        .summary-card.warning .number {{ color: #f59e0b; }}
        .summary-card.error .number {{ color: #8b5cf6; }}
        
        .checks {{
            padding: 40px;
        }}
        
        .check-item {{
            background: white;
            border: 1px solid #e5e7eb;
            border-radius: 8px;
            margin-bottom: 20px;
            overflow: hidden;
            transition: box-shadow 0.2s;
        }}
        
        .check-item:hover {{
            box-shadow: 0 4px 12px rgba(0,0,0,0.1);
        }}
        
        .check-header {{
            padding: 20px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            cursor: pointer;
            background: #fafafa;
        }}
        
        .check-header:hover {{
            background: #f5f5f5;
        }}
        
        .check-title {{
            flex: 1;
        }}
        
        .check-title h3 {{
            font-size: 18px;
            margin-bottom: 4px;
        }}
        
        .check-title p {{
            color: #666;
            font-size: 14px;
        }}
        
        .status-badge {{
            padding: 8px 16px;
            border-radius: 20px;
            font-weight: 600;
            font-size: 12px;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }}
        
        .status-badge.pass {{
            background: #d1fae5;
            color: #065f46;
        }}
        
        .status-badge.fail {{
            background: #fee2e2;
            color: #991b1b;
        }}
        
        .status-badge.warning {{
            background: #fef3c7;
            color: #92400e;
        }}
        
        .status-badge.error {{
            background: #ede9fe;
            color: #5b21b6;
        }}
        
        .check-details {{
            padding: 20px;
            border-top: 1px solid #e5e7eb;
            background: white;
            display: none;
        }}
        
        .check-details.active {{
            display: block;
        }}
        
        .detail-section {{
            margin-bottom: 20px;
        }}
        
        .detail-section h4 {{
            font-size: 14px;
            color: #666;
            margin-bottom: 10px;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }}
        
        .detail-content {{
            background: #f9fafb;
            padding: 16px;
            border-radius: 6px;
            font-family: 'Monaco', 'Courier New', monospace;
            font-size: 13px;
            overflow-x: auto;
        }}
        
        table {{
            width: 100%;
            border-collapse: collapse;
            font-size: 13px;
        }}
        
        table th {{
            background: #374151;
            color: white;
            padding: 12px;
            text-align: left;
            font-weight: 600;
        }}
        
        table td {{
            padding: 10px 12px;
            border-bottom: 1px solid #e5e7eb;
        }}
        
        table tr:hover {{
            background: #f9fafb;
        }}
        
        .toggle-icon {{
            margin-left: 10px;
            transition: transform 0.2s;
        }}
        
        .toggle-icon.active {{
            transform: rotate(180deg);
        }}
        
        .footer {{
            padding: 20px;
            text-align: center;
            color: #666;
            font-size: 12px;
            background: #f8f9fa;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🔄 Database Migration Validation Report</h1>
            <div class="timestamp">Generated: {timestamp}</div>
        </div>
        
        <div class="summary">
            <div class="summary-card pass">
                <div class="number">{passed}</div>
                <div class="label">Passed</div>
            </div>
            <div class="summary-card fail">
                <div class="number">{failed}</div>
                <div class="label">Failed</div>
            </div>
            <div class="summary-card warning">
                <div class="number">{warnings}</div>
                <div class="label">Warnings</div>
            </div>
            <div class="summary-card error">
                <div class="number">{errors}</div>
                <div class="label">Errors</div>
            </div>
        </div>
        
        <div class="checks">
"""
        
        # Add each check
        for idx, check in enumerate(self.checks):
            status_class = check.status.lower() if check.status else "error"
            status_icon = {
                "PASS": "✓",
                "FAIL": "✗",
                "WARNING": "⚠",
                "ERROR": "⚠"
            }.get(check.status, "?")
            
            html += f"""
            <div class="check-item">
                <div class="check-header" onclick="toggleDetails({idx})">
                    <div class="check-title">
                        <h3>{status_icon} {check.name}</h3>
                        <p>{check.description}</p>
                    </div>
                    <span class="status-badge {status_class}">{check.status}</span>
                    <span class="toggle-icon" id="icon-{idx}">▼</span>
                </div>
                <div class="check-details" id="details-{idx}">
                    <div class="detail-section">
                        <h4>Status Details</h4>
                        <div class="detail-content">{check.details or 'No additional details'}</div>
                    </div>
                    
                    <div class="detail-section">
                        <h4>Source Database Results ({len(check.source_result['rows'])} rows)</h4>
                        {self._render_table(check.source_result)}
                    </div>
                    
                    <div class="detail-section">
                        <h4>Target Database Results ({len(check.target_result['rows'])} rows)</h4>
                        {self._render_table(check.target_result)}
                    </div>
                </div>
            </div>
"""
        
        html += """
        </div>
        
        <div class="footer">
            Oracle Database Migration Validator | Generated by db_migration_validator.py
        </div>
    </div>
    
    <script>
        function toggleDetails(index) {
            const details = document.getElementById('details-' + index);
            const icon = document.getElementById('icon-' + index);
            
            details.classList.toggle('active');
            icon.classList.toggle('active');
        }
    </script>
</body>
</html>
"""
        
        # Write to file
        with open(output_file, 'w', encoding='utf-8') as f:
            f.write(html)
        
        print(f"✓ HTML report generated: {output_file}")
        print(f"\n📊 Summary:")
        print(f"   ✓ Passed:   {passed}")
        print(f"   ✗ Failed:   {failed}")
        print(f"   ⚠ Warnings: {warnings}")
        print(f"   ⚠ Errors:   {errors}")
    
    def _render_table(self, result: Dict) -> str:
        """Render result data as HTML table"""
        if not result['rows']:
            return '<div class="detail-content">No data</div>'
        
        # Limit to first 50 rows for readability
        rows = result['rows'][:50]
        has_more = len(result['rows']) > 50
        
        html = '<table><thead><tr>'
        for col in result['columns']:
            html += f'<th>{col}</th>'
        html += '</tr></thead><tbody>'
        
        for row in rows:
            html += '<tr>'
            for cell in row:
                html += f'<td>{cell}</td>'
            html += '</tr>'
        
        html += '</tbody></table>'
        
        if has_more:
            html += f'<div style="padding: 10px; color: #666; font-size: 12px;">Showing first 50 of {len(result["rows"])} rows</div>'
        
        return html
    
    def run(self, output_file: str):
        """Main execution flow"""
        try:
            if not self.initialize_connections():
                print("\n✗ Failed to initialize database connections")
                return False
            
            self.load_validation_checks()
            self.run_validation()
            self.generate_html_report(output_file)
            
            return True
            
        finally:
            # Cleanup
            if self.source_db:
                self.source_db.close()
            if self.target_db:
                self.target_db.close()


def main():
    parser = argparse.ArgumentParser(
        description='Oracle Database Migration Validator',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Example config.yaml:
---
source_database:
  host: source-oracle-db.region.rds.amazonaws.com
  port: 1521
  service_name: ORCL
  username: your_schema
  password: your_password

target_database:
  host: target-oracle-db.region.rds.amazonaws.com
  port: 1521
  service_name: ORCL
  username: your_schema
  password: your_password

schemas:
  - YOUR_SCHEMA1
  - YOUR_SCHEMA2
        """
    )
    
    parser.add_argument(
        '--config', '-c',
        required=True,
        help='Path to YAML configuration file'
    )
    
    parser.add_argument(
        '--output', '-o',
        default=f'migration_validation_report_{datetime.now().strftime("%Y%m%d_%H%M%S")}.html',
        help='Output HTML report file (default: migration_validation_report_TIMESTAMP.html)'
    )
    
    args = parser.parse_args()
    
    # Load configuration
    try:
        with open(args.config, 'r') as f:
            config = yaml.safe_load(f)
    except Exception as e:
        print(f"✗ Failed to load configuration: {str(e)}")
        return 1
    
    # Validate config
    required_keys = ['source_database', 'target_database', 'schemas']
    if not all(key in config for key in required_keys):
        print(f"✗ Configuration must contain: {', '.join(required_keys)}")
        return 1
    
    # Run validation
    print("\n" + "="*60)
    print("ORACLE DATABASE MIGRATION VALIDATOR")
    print("="*60)
    
    validator = MigrationValidator(config)
    success = validator.run(args.output)
    
    if success:
        print(f"\n✓ Validation complete! Open the report:")
        print(f"  file://{Path(args.output).absolute()}")
        return 0
    else:
        print("\n✗ Validation failed")
        return 1


if __name__ == "__main__":
    sys.exit(main())
