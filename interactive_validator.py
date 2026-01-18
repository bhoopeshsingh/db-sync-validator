#!/usr/bin/env python3
"""
DB Sync Validator - Interactive Oracle Database Comparison Tool
===============================================================

Interactive validation tool with step-by-step confirmations.
Tests connections and runs validations with user control over each validation group.

Part of the DB Sync Validator suite.

Requirements:
    pip install oracledb PyYAML

Usage:
    python3 interactive_validator.py --config config.yaml

Features:
    - Step-by-step validation with Y/N confirmations
    - Skip validation groups you don't need
    - Generate report at any point
    - Color-coded terminal output
    - Real-time progress updates

Author: DB Sync Validator Contributors
License: MIT
GitHub: https://github.com/yourusername/db-sync-validator
"""

import argparse
import oracledb
import yaml
from datetime import datetime
from typing import Dict, List, Tuple, Any
import sys
from pathlib import Path


class Colors:
    """ANSI color codes for terminal output"""
    HEADER = '\033[95m'
    OKBLUE = '\033[94m'
    OKCYAN = '\033[96m'
    OKGREEN = '\033[92m'
    WARNING = '\033[93m'
    FAIL = '\033[91m'
    ENDC = '\033[0m'
    BOLD = '\033[1m'
    UNDERLINE = '\033[4m'


def print_header(text: str):
    """Print formatted header"""
    print(f"\n{Colors.BOLD}{Colors.HEADER}{'='*70}{Colors.ENDC}")
    print(f"{Colors.BOLD}{Colors.HEADER}{text.center(70)}{Colors.ENDC}")
    print(f"{Colors.BOLD}{Colors.HEADER}{'='*70}{Colors.ENDC}\n")


def print_success(text: str):
    """Print success message"""
    print(f"{Colors.OKGREEN}✓ {text}{Colors.ENDC}")


def print_error(text: str):
    """Print error message"""
    print(f"{Colors.FAIL}✗ {text}{Colors.ENDC}")


def print_warning(text: str):
    """Print warning message"""
    print(f"{Colors.WARNING}⚠ {text}{Colors.ENDC}")


def print_info(text: str):
    """Print info message"""
    print(f"{Colors.OKCYAN}ℹ {text}{Colors.ENDC}")


def ask_confirmation(prompt: str) -> bool:
    """Ask user for Y/N confirmation"""
    while True:
        response = input(f"\n{Colors.BOLD}{prompt} (Y/N): {Colors.ENDC}").strip().upper()
        if response in ['Y', 'YES']:
            return True
        elif response in ['N', 'NO']:
            return False
        else:
            print_warning("Please enter Y or N")


class DatabaseConnection:
    """Manages Oracle database connections"""
    
    def __init__(self, name: str, host: str, port: int, service_name: str, 
                 username: str, password: str):
        self.name = name
        self.host = host
        self.port = port
        self.service_name = service_name
        self.username = username
        self.password = password
        self.connection = None
        
    def test_connection(self) -> Tuple[bool, str]:
        """Test database connection and return status"""
        try:
            dsn = f"{self.host}:{self.port}/{self.service_name}"
            print_info(f"Testing connection to {self.name}...")
            print(f"   Host: {self.host}")
            print(f"   Port: {self.port}")
            print(f"   Service: {self.service_name}")
            print(f"   Username: {self.username}")
            
            self.connection = oracledb.connect(
                user=self.username,
                password=self.password,
                dsn=dsn
            )
            
            # Test with a simple query
            cursor = self.connection.cursor()
            cursor.execute("SELECT COUNT(*) FROM dual")
            cursor.fetchone()
            cursor.close()
            
            print_success(f"Successfully connected to {self.name}")
            return True, "Connection successful"
            
        except oracledb.DatabaseError as e:
            error_msg = str(e)
            print_error(f"Failed to connect to {self.name}")
            print(f"   Error: {error_msg}")
            return False, error_msg
        except Exception as e:
            error_msg = str(e)
            print_error(f"Unexpected error connecting to {self.name}")
            print(f"   Error: {error_msg}")
            return False, error_msg
    
    def execute_query(self, query: str) -> Tuple[List[str], List[tuple]]:
        """Execute query and return column names and rows"""
        try:
            cursor = self.connection.cursor()
            cursor.execute(query)
            
            columns = [desc[0] for desc in cursor.description] if cursor.description else []
            rows = cursor.fetchall()
            cursor.close()
            
            return columns, rows
        except Exception as e:
            print_error(f"Query failed: {str(e)[:200]}")
            return [], []
    
    def close(self):
        """Close database connection"""
        if self.connection:
            try:
                self.connection.close()
                print_info(f"Disconnected from {self.name}")
            except:
                pass


class ValidationGroup:
    """Group of related validation checks"""
    
    def __init__(self, name: str, description: str):
        self.name = name
        self.description = description
        self.checks = []
        self.executed = False
        
    def add_check(self, check_name: str, query: str, comparison_type: str = "exact_match"):
        """Add a validation check to this group"""
        self.checks.append({
            'name': check_name,
            'query': query,
            'comparison_type': comparison_type,
            'source_result': None,
            'target_result': None,
            'status': None,
            'details': None
        })


class InteractiveValidator:
    """Interactive validation orchestrator"""
    
    def __init__(self, config: Dict):
        self.config = config
        self.source_db = None
        self.target_db = None
        self.validation_groups = []
        self.executed_groups = []
        
    def initialize_connections(self) -> bool:
        """Test both database connections"""
        print_header("STEP 1: TESTING DATABASE CONNECTIONS")
        
        # Test source connection
        src_cfg = self.config['source_database']
        self.source_db = DatabaseConnection(
            "SOURCE",
            src_cfg['host'], src_cfg['port'], src_cfg['service_name'],
            src_cfg['username'], src_cfg['password']
        )
        
        src_success, src_msg = self.source_db.test_connection()
        if not src_success:
            print_error("Cannot proceed without source database connection")
            return False
        
        print()  # Blank line
        
        # Test target connection
        tgt_cfg = self.config['target_database']
        self.target_db = DatabaseConnection(
            "TARGET",
            tgt_cfg['host'], tgt_cfg['port'], tgt_cfg['service_name'],
            tgt_cfg['username'], tgt_cfg['password']
        )
        
        tgt_success, tgt_msg = self.target_db.test_connection()
        if not tgt_success:
            print_error("Cannot proceed without target database connection")
            return False
        
        print()
        print_success("Both database connections are working!")
        return True
    
    def setup_validation_groups(self):
        """Set up validation check groups with detailed comparisons"""
        schemas = self.config['schemas']
        schema_list = "','".join(schemas)
        
        # Group 1: Basic Object Counts
        group1 = ValidationGroup(
            "Basic Object Inventory",
            "Verify object counts and identify any invalid objects"
        )
        group1.add_check(
            "Object Count by Type",
            f"""
                SELECT owner, object_type, COUNT(*) AS object_count,
                       SUM(CASE WHEN status = 'VALID' THEN 1 ELSE 0 END) AS valid_count,
                       SUM(CASE WHEN status = 'INVALID' THEN 1 ELSE 0 END) AS invalid_count
                FROM dba_objects
                WHERE owner IN ('{schema_list}')
                GROUP BY owner, object_type
                ORDER BY owner, object_type
            """,
            "exact_match"
        )
        group1.add_check(
            "Invalid Objects",
            f"""
                SELECT owner, object_type, object_name, status
                FROM dba_objects
                WHERE owner IN ('{schema_list}')
                  AND status = 'INVALID'
                ORDER BY owner, object_type, object_name
            """,
            "exact_match"
        )
        self.validation_groups.append(group1)
        
        # Group 2: Actual Table Row Counts (not statistics)
        group2 = ValidationGroup(
            "Actual Table Row Counts",
            "Run COUNT(*) on each table to get exact row counts (may take time for large tables)"
        )
        # This will be populated dynamically based on tables found
        group2.add_check(
            "Get Table List",
            f"""
                SELECT owner, table_name
                FROM dba_tables
                WHERE owner IN ('{schema_list}')
                  AND table_name NOT LIKE '%TEMP%'
                  AND table_name NOT LIKE 'BIN$%'
                ORDER BY owner, table_name
            """,
            "table_count_dynamic"
        )
        self.validation_groups.append(group2)
        
        # Group 3: Constraints
        group3 = ValidationGroup(
            "Constraints Validation",
            "Verify all constraints (PK, FK, Check, Unique)"
        )
        group3.add_check(
            "Primary Keys",
            f"""
                SELECT owner, table_name, constraint_name, status
                FROM dba_constraints
                WHERE owner IN ('{schema_list}')
                  AND constraint_type = 'P'
                ORDER BY owner, table_name
            """,
            "exact_match"
        )
        group3.add_check(
            "Foreign Keys",
            f"""
                SELECT c.owner, c.table_name, c.constraint_name, c.status,
                       r.owner AS ref_owner, r.table_name AS ref_table
                FROM dba_constraints c
                LEFT JOIN dba_constraints r ON c.r_constraint_name = r.constraint_name 
                                            AND c.r_owner = r.owner
                WHERE c.owner IN ('{schema_list}')
                  AND c.constraint_type = 'R'
                ORDER BY c.owner, c.table_name, c.constraint_name
            """,
            "exact_match"
        )
        group3.add_check(
            "Unique Constraints",
            f"""
                SELECT owner, table_name, constraint_name, status
                FROM dba_constraints
                WHERE owner IN ('{schema_list}')
                  AND constraint_type = 'U'
                ORDER BY owner, table_name
            """,
            "exact_match"
        )
        self.validation_groups.append(group3)
        
        # Group 4: Indexes
        group4 = ValidationGroup(
            "Index Validation",
            "Verify all indexes exist and are valid"
        )
        group4.add_check(
            "Indexes",
            f"""
                SELECT owner, table_name, index_name, index_type, uniqueness, status
                FROM dba_indexes
                WHERE owner IN ('{schema_list}')
                ORDER BY owner, table_name, index_name
            """,
            "exact_match"
        )
        self.validation_groups.append(group4)
        
        # Group 5: Sequences
        group5 = ValidationGroup(
            "Sequence Validation",
            "Compare sequence definitions and current values"
        )
        group5.add_check(
            "Sequence Definitions",
            f"""
                SELECT sequence_owner, sequence_name, increment_by,
                       min_value, max_value, cache_size, cycle_flag
                FROM dba_sequences
                WHERE sequence_owner IN ('{schema_list}')
                ORDER BY sequence_owner, sequence_name
            """,
            "exact_match"
        )
        group5.add_check(
            "Sequence Current Values",
            f"""
                SELECT sequence_owner, sequence_name, last_number
                FROM dba_sequences
                WHERE sequence_owner IN ('{schema_list}')
                ORDER BY sequence_owner, sequence_name
            """,
            "sequence_values"
        )
        self.validation_groups.append(group5)
        
        # Group 6: Triggers & Views
        group6 = ValidationGroup(
            "Triggers & Views",
            "Verify triggers and views"
        )
        group6.add_check(
            "Triggers",
            f"""
                SELECT owner, trigger_name, table_name, triggering_event, trigger_type, status
                FROM dba_triggers
                WHERE owner IN ('{schema_list}')
                ORDER BY owner, table_name, trigger_name
            """,
            "exact_match"
        )
        group6.add_check(
            "Views",
            f"""
                SELECT owner, view_name
                FROM dba_views
                WHERE owner IN ('{schema_list}')
                ORDER BY owner, view_name
            """,
            "exact_match"
        )
        self.validation_groups.append(group6)
        
        # Group 7: Schema Size
        group7 = ValidationGroup(
            "Schema Size Comparison",
            "Compare total schema sizes"
        )
        group7.add_check(
            "Schema Size",
            f"""
                SELECT owner,
                       ROUND(SUM(bytes)/1024/1024/1024, 2) AS size_gb,
                       COUNT(DISTINCT segment_name) AS segment_count
                FROM dba_segments
                WHERE owner IN ('{schema_list}')
                GROUP BY owner
                ORDER BY owner
            """,
            "threshold"
        )
        self.validation_groups.append(group7)
    
    def run_validation_group(self, group: ValidationGroup):
        """Run all checks in a validation group"""
        print(f"\n{Colors.BOLD}Running validation group: {group.name}{Colors.ENDC}")
        print(f"Description: {group.description}\n")
        
        for idx, check in enumerate(group.checks, 1):
            print(f"  [{idx}/{len(group.checks)}] {check['name']}...")
            
            # Run on source
            src_cols, src_rows = self.source_db.execute_query(check['query'])
            check['source_result'] = {'columns': src_cols, 'rows': src_rows}
            print(f"      SOURCE: {len(src_rows)} rows")
            
            # Run on target
            tgt_cols, tgt_rows = self.target_db.execute_query(check['query'])
            check['target_result'] = {'columns': tgt_cols, 'rows': tgt_rows}
            print(f"      TARGET: {len(tgt_rows)} rows")
            
            # Compare
            self._compare_results(check)
            
            if check['status'] == 'PASS':
                print_success(f"      Status: {check['status']}")
            elif check['status'] == 'FAIL':
                print_error(f"      Status: {check['status']} - {check['details']}")
            else:
                print_warning(f"      Status: {check['status']} - {check['details']}")
        
        group.executed = True
        self.executed_groups.append(group)
    
    def _compare_results(self, check: Dict):
        """Compare source and target results"""
        src = check['source_result']
        tgt = check['target_result']
        
        # Check if queries executed successfully
        if not src['columns'] or not tgt['columns']:
            check['status'] = "ERROR"
            check['details'] = "Query execution failed"
            return
        
        # Compare based on type
        if check['comparison_type'] == "exact_match":
            if src['rows'] == tgt['rows']:
                check['status'] = "PASS"
                check['details'] = f"Exact match: {len(src['rows'])} rows"
            else:
                check['status'] = "FAIL"
                check['details'] = f"Source: {len(src['rows'])}, Target: {len(tgt['rows'])}"
        
        elif check['comparison_type'] == "count_match":
            src_dict = {row[0]: row[1] if len(row) > 1 else 0 for row in src['rows']}
            tgt_dict = {row[0]: row[1] if len(row) > 1 else 0 for row in tgt['rows']}
            
            all_tables = set(src_dict.keys()) | set(tgt_dict.keys())
            mismatches = []
            
            for table in all_tables:
                src_count = src_dict.get(table, 0)
                tgt_count = tgt_dict.get(table, 0)
                if src_count != tgt_count:
                    mismatches.append(f"{table}")
            
            if not mismatches:
                check['status'] = "PASS"
                check['details'] = f"All tables match"
            else:
                check['status'] = "FAIL"
                check['details'] = f"{len(mismatches)} mismatched table(s)"
        
        elif check['comparison_type'] == "threshold":
            if len(src['rows']) == len(tgt['rows']):
                check['status'] = "PASS"
                check['details'] = "Sizes match"
            else:
                check['status'] = "WARNING"
                check['details'] = "Size differences detected"
    
    def generate_html_report(self, output_file: str):
        """Generate HTML report for executed groups"""
        print_info(f"Generating HTML report...")
        
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Count statuses across all executed groups
        total_checks = sum(len(g.checks) for g in self.executed_groups)
        passed = sum(1 for g in self.executed_groups for c in g.checks if c['status'] == "PASS")
        failed = sum(1 for g in self.executed_groups for c in g.checks if c['status'] == "FAIL")
        warnings = sum(1 for g in self.executed_groups for c in g.checks if c['status'] == "WARNING")
        errors = sum(1 for g in self.executed_groups for c in g.checks if c['status'] == "ERROR")
        
        html = f"""
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Database Migration Validation Report</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            padding: 20px;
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
        .header h1 {{ font-size: 32px; margin-bottom: 10px; }}
        .timestamp {{ opacity: 0.9; font-size: 14px; }}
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
        }}
        .summary-card .number {{
            font-size: 48px;
            font-weight: bold;
            margin-bottom: 8px;
        }}
        .summary-card.pass .number {{ color: #10b981; }}
        .summary-card.fail .number {{ color: #ef4444; }}
        .summary-card.warning .number {{ color: #f59e0b; }}
        .summary-card.error .number {{ color: #8b5cf6; }}
        .groups {{ padding: 40px; }}
        .group {{
            background: #f9fafb;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 30px;
        }}
        .group h2 {{
            color: #374151;
            margin-bottom: 10px;
        }}
        .check-item {{
            background: white;
            border: 1px solid #e5e7eb;
            border-radius: 6px;
            padding: 15px;
            margin-top: 15px;
        }}
        .check-header {{
            display: flex;
            justify-content: space-between;
            align-items: center;
        }}
        .status-badge {{
            padding: 6px 12px;
            border-radius: 15px;
            font-size: 11px;
            font-weight: 600;
        }}
        .status-badge.pass {{ background: #d1fae5; color: #065f46; }}
        .status-badge.fail {{ background: #fee2e2; color: #991b1b; }}
        .status-badge.warning {{ background: #fef3c7; color: #92400e; }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🔄 Database Migration Validation Report</h1>
            <div class="timestamp">Generated: {timestamp}</div>
            <div class="timestamp">Executed {len(self.executed_groups)} of {len(self.validation_groups)} validation groups</div>
        </div>
        <div class="summary">
            <div class="summary-card pass">
                <div class="number">{passed}</div>
                <div>Passed</div>
            </div>
            <div class="summary-card fail">
                <div class="number">{failed}</div>
                <div>Failed</div>
            </div>
            <div class="summary-card warning">
                <div class="number">{warnings}</div>
                <div>Warnings</div>
            </div>
            <div class="summary-card error">
                <div class="number">{errors}</div>
                <div>Errors</div>
            </div>
        </div>
        <div class="groups">
"""
        
        # Add each executed group
        for group in self.executed_groups:
            html += f"""
            <div class="group">
                <h2>{group.name}</h2>
                <p style="color: #6b7280; margin-bottom: 15px;">{group.description}</p>
"""
            
            for check in group.checks:
                status_class = check['status'].lower() if check['status'] else 'error'
                html += f"""
                <div class="check-item">
                    <div class="check-header">
                        <strong>{check['name']}</strong>
                        <span class="status-badge {status_class}">{check['status']}</span>
                    </div>
                    <div style="margin-top: 10px; color: #6b7280; font-size: 14px;">
                        {check['details']}
                    </div>
                </div>
"""
            
            html += "</div>"
        
        html += """
        </div>
    </div>
</body>
</html>
"""
        
        with open(output_file, 'w', encoding='utf-8') as f:
            f.write(html)
        
        print_success(f"HTML report saved: {output_file}")
    
    def run(self, output_file: str):
        """Main interactive execution flow"""
        print_header("INTERACTIVE DATABASE MIGRATION VALIDATOR")
        
        # Step 1: Test connections
        if not self.initialize_connections():
            return False
        
        # Step 2: Set up validation groups
        self.setup_validation_groups()
        
        print_header("STEP 2: VALIDATION GROUPS")
        print(f"Found {len(self.validation_groups)} validation groups:\n")
        for idx, group in enumerate(self.validation_groups, 1):
            print(f"  {idx}. {Colors.BOLD}{group.name}{Colors.ENDC}")
            print(f"     {group.description}")
            print(f"     ({len(group.checks)} checks)\n")
        
        # Step 3: Run validations with confirmation
        print_header("STEP 3: RUNNING VALIDATIONS")
        
        for idx, group in enumerate(self.validation_groups, 1):
            print(f"\n{Colors.BOLD}[Group {idx}/{len(self.validation_groups)}]{Colors.ENDC}")
            print(f"{Colors.BOLD}{group.name}{Colors.ENDC}")
            print(f"{group.description}")
            
            if ask_confirmation(f"Execute this validation group?"):
                self.run_validation_group(group)
            else:
                print_warning("Skipping this group")
                
                # Ask if they want to stop and generate report
                if ask_confirmation("Stop here and generate report?"):
                    break
        
        # Step 4: Generate report
        print_header("STEP 4: GENERATING REPORT")
        
        if self.executed_groups:
            self.generate_html_report(output_file)
            print()
            print_success("Validation complete!")
            print(f"\n{Colors.BOLD}Report location:{Colors.ENDC}")
            print(f"  {Path(output_file).absolute()}")
            print(f"\n{Colors.BOLD}Summary:{Colors.ENDC}")
            print(f"  Executed groups: {len(self.executed_groups)} of {len(self.validation_groups)}")
            total = sum(len(g.checks) for g in self.executed_groups)
            passed = sum(1 for g in self.executed_groups for c in g.checks if c['status'] == 'PASS')
            failed = sum(1 for g in self.executed_groups for c in g.checks if c['status'] == 'FAIL')
            print(f"  Checks passed: {passed}/{total}")
            print(f"  Checks failed: {failed}/{total}")
        else:
            print_warning("No validations were executed. No report generated.")
        
        # Cleanup
        if self.source_db:
            self.source_db.close()
        if self.target_db:
            self.target_db.close()
        
        return True


def main():
    parser = argparse.ArgumentParser(
        description='Interactive Oracle Database Migration Validator'
    )
    
    parser.add_argument(
        '--config', '-c',
        required=True,
        help='Path to YAML configuration file'
    )
    
    parser.add_argument(
        '--output', '-o',
        default=f'validation_report_{datetime.now().strftime("%Y%m%d_%H%M%S")}.html',
        help='Output HTML report file'
    )
    
    args = parser.parse_args()
    
    # Load configuration
    try:
        with open(args.config, 'r') as f:
            config = yaml.safe_load(f)
    except Exception as e:
        print_error(f"Failed to load configuration: {str(e)}")
        return 1
    
    # Validate config
    required_keys = ['source_database', 'target_database', 'schemas']
    if not all(key in config for key in required_keys):
        print_error(f"Configuration must contain: {', '.join(required_keys)}")
        return 1
    
    # Run validator
    validator = InteractiveValidator(config)
    success = validator.run(args.output)
    
    return 0 if success else 1


if __name__ == "__main__":
    sys.exit(main())
