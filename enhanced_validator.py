#!/usr/bin/env python3
"""
DB Sync Validator - Enhanced Interactive Oracle Database Comparison Tool
============================================================================

Comprehensive database validation tool for Oracle migration projects.
Performs deep comparison between source and target databases with detailed
row-level analysis and generates professional Excel reports.

Part of the DB Sync Validator suite - Essential for database migrations
where you need to ensure target database is perfectly synchronized with source.

Requirements:
    pip install oracledb PyYAML openpyxl

Usage:
    # Interactive mode (step-by-step validation)
    python3 enhanced_validator.py --config config.yaml
    
    # Automated mode (no prompts)
    python3 enhanced_validator.py --config config.yaml --auto
    
    # Custom output file
    python3 enhanced_validator.py --config config.yaml --output report.xlsx

Features:
    - Actual COUNT(*) queries on every table
    - Constraint validation (PKs, FKs, Indexes)
    - Sequence value comparison
    - Database object inventory (procedures, functions, triggers)
    - Active connection monitoring
    - Beautiful Excel reports with color-coded results
    - Interactive mode with Y/N confirmations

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
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


class Colors:
    """ANSI color codes"""
    HEADER = '\033[95m'
    OKBLUE = '\033[94m'
    OKCYAN = '\033[96m'
    OKGREEN = '\033[92m'
    WARNING = '\033[93m'
    FAIL = '\033[91m'
    ENDC = '\033[0m'
    BOLD = '\033[1m'


def print_header(text: str):
    print(f"\n{Colors.BOLD}{Colors.HEADER}{'='*70}{Colors.ENDC}")
    print(f"{Colors.BOLD}{Colors.HEADER}{text.center(70)}{Colors.ENDC}")
    print(f"{Colors.BOLD}{Colors.HEADER}{'='*70}{Colors.ENDC}\n")


def print_success(text: str):
    print(f"{Colors.OKGREEN}✓ {text}{Colors.ENDC}")


def print_error(text: str):
    print(f"{Colors.FAIL}✗ {text}{Colors.ENDC}")


def print_warning(text: str):
    print(f"{Colors.WARNING}⚠ {text}{Colors.ENDC}")


def print_info(text: str):
    print(f"{Colors.OKCYAN}ℹ {text}{Colors.ENDC}")


def ask_confirmation(prompt: str) -> bool:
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
        """Test database connection"""
        try:
            dsn = f"{self.host}:{self.port}/{self.service_name}"
            print_info(f"Testing {self.name} connection...")
            print(f"   Host: {self.host}")
            print(f"   Service: {self.service_name}")
            
            self.connection = oracledb.connect(
                user=self.username,
                password=self.password,
                dsn=dsn
            )
            
            cursor = self.connection.cursor()
            cursor.execute("SELECT COUNT(*) FROM dual")
            cursor.fetchone()
            cursor.close()
            
            print_success(f"{self.name} connection successful")
            return True, "Success"
            
        except Exception as e:
            print_error(f"{self.name} connection failed: {str(e)}")
            return False, str(e)
    
    def execute_query(self, query: str) -> Tuple[List[str], List[tuple]]:
        """Execute query and return results"""
        try:
            cursor = self.connection.cursor()
            cursor.execute(query)
            columns = [desc[0] for desc in cursor.description] if cursor.description else []
            rows = cursor.fetchall()
            cursor.close()
            return columns, rows
        except Exception as e:
            print_error(f"Query failed: {str(e)[:150]}")
            return [], []
    
    def close(self):
        if self.connection:
            try:
                self.connection.close()
                print_info(f"Disconnected from {self.name}")
            except:
                pass


class EnhancedValidator:
    """Enhanced validator with detailed comparisons"""
    
    def __init__(self, config: Dict, auto_mode: bool = False):
        self.config = config
        self.source_db = None
        self.target_db = None
        self.results = []
        self.auto_mode = auto_mode
        
    def initialize_connections(self) -> bool:
        """Test both connections"""
        print_header("STEP 1: TESTING CONNECTIONS")
        
        src_cfg = self.config['source_database']
        self.source_db = DatabaseConnection(
            "SOURCE",
            src_cfg['host'], src_cfg['port'], src_cfg['service_name'],
            src_cfg['username'], src_cfg['password']
        )
        
        if not self.source_db.test_connection()[0]:
            return False
        
        print()
        
        tgt_cfg = self.config['target_database']
        self.target_db = DatabaseConnection(
            "TARGET",
            tgt_cfg['host'], tgt_cfg['port'], tgt_cfg['service_name'],
            tgt_cfg['username'], tgt_cfg['password']
        )
        
        if not self.target_db.test_connection()[0]:
            return False
        
        print_success("Both connections established!")
        return True
    
    def validate_table_row_counts(self):
        """Run actual COUNT(*) queries on each table"""
        print_header("ACTUAL TABLE ROW COUNTS")
        
        schemas = self.config['schemas']
        # Oracle stores schema names in UPPERCASE
        schema_list = "','".join([s.upper() for s in schemas])
        
        # Get list of tables - try dba_tables first, fallback to all_tables
        print_info("Fetching table list...")
        
        # Try dba_tables first
        query = f"""
            SELECT owner, table_name
            FROM dba_tables
            WHERE owner IN ('{schema_list}')
              AND table_name NOT LIKE '%TEMP%'
              AND table_name NOT LIKE 'BIN$%'
            ORDER BY owner, table_name
        """
        
        cols, tables = self.source_db.execute_query(query)
        
        # If dba_tables failed or returned nothing, try all_tables
        if not tables:
            print_info("Trying all_tables view...")
            query = f"""
                SELECT owner, table_name
                FROM all_tables
                WHERE owner IN ('{schema_list}')
                  AND table_name NOT LIKE '%TEMP%'
                  AND table_name NOT LIKE 'BIN$%'
                ORDER BY owner, table_name
            """
            cols, tables = self.source_db.execute_query(query)
        
        # If still nothing, try user_tables (current user's tables)
        if not tables:
            print_info("Trying user_tables view...")
            query = """
                SELECT USER AS owner, table_name
                FROM user_tables
                WHERE table_name NOT LIKE '%TEMP%'
                  AND table_name NOT LIKE 'BIN$%'
                ORDER BY table_name
            """
            cols, tables = self.source_db.execute_query(query)
        
        if not tables:
            print_error("No tables found! Check:")
            print("  1. Schema name in config.yaml (should match actual schema)")
            print("  2. User has SELECT privilege on tables")
            print(f"  3. Searched for schema: {schema_list}")
            return
        
        print(f"Found {len(tables)} tables to validate\n")
        
        if not self.auto_mode:
            if not ask_confirmation(f"Run COUNT(*) on all {len(tables)} tables? (This may take time)"):
                return
        
        table_counts = []
        
        for idx, (owner, table_name) in enumerate(tables, 1):
            full_name = f"{owner}.{table_name}"
            print(f"[{idx}/{len(tables)}] Counting {full_name}...")
            
            # Run COUNT on source
            src_query = f"SELECT COUNT(*) FROM {owner}.{table_name}"
            _, src_rows = self.source_db.execute_query(src_query)
            src_count = src_rows[0][0] if src_rows else 0
            
            # Run COUNT on target
            tgt_query = f"SELECT COUNT(*) FROM {owner}.{table_name}"
            _, tgt_rows = self.target_db.execute_query(tgt_query)
            tgt_count = tgt_rows[0][0] if tgt_rows else 0
            
            diff = tgt_count - src_count
            status = "PASS" if diff == 0 else "FAIL"
            
            table_counts.append({
                'table': full_name,
                'source_count': src_count,
                'target_count': tgt_count,
                'difference': diff,
                'status': status
            })
            
            if status == "PASS":
                print(f"  ✓ Match: {src_count:,} rows")
            else:
                print(f"  ✗ MISMATCH - Source: {src_count:,}, Target: {tgt_count:,}, Diff: {diff:+,}")
        
        self.results.append({
            'category': 'Table Row Counts',
            'type': 'table_counts',
            'data': table_counts
        })
        
        # Summary
        total = len(table_counts)
        passed = sum(1 for t in table_counts if t['status'] == 'PASS')
        failed = sum(1 for t in table_counts if t['status'] == 'FAIL')
        
        print(f"\n{Colors.BOLD}Summary:{Colors.ENDC}")
        print(f"  Total tables: {total}")
        print_success(f"  Matched: {passed}")
        if failed > 0:
            print_error(f"  Mismatched: {failed}")
    
    def validate_constraints(self):
        """Validate constraints with details"""
        print_header("CONSTRAINT VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        # Primary Keys
        print_info("Checking Primary Keys...")
        pk_query = f"""
            SELECT owner, table_name, constraint_name, status
            FROM dba_constraints
            WHERE owner IN ('{schema_list}')
              AND constraint_type = 'P'
            ORDER BY owner, table_name
        """
        
        src_cols, src_pks = self.source_db.execute_query(pk_query)
        tgt_cols, tgt_pks = self.target_db.execute_query(pk_query)
        
        src_set = set(src_pks)
        tgt_set = set(tgt_pks)
        
        missing_in_target = src_set - tgt_set
        extra_in_target = tgt_set - src_set
        
        if src_pks == tgt_pks:
            print_success(f"Primary Keys match ({len(src_pks)} constraints)")
            status = "PASS"
        else:
            print_error(f"Primary Keys mismatch!")
            if missing_in_target:
                print(f"  Missing in target: {len(missing_in_target)}")
            if extra_in_target:
                print(f"  Extra in target: {len(extra_in_target)}")
            status = "FAIL"
        
        self.results.append({
            'category': 'Primary Keys',
            'type': 'constraint',
            'status': status,
            'source_count': len(src_pks),
            'target_count': len(tgt_pks),
            'missing_in_target': list(missing_in_target),
            'extra_in_target': list(extra_in_target),
            'source_data': src_pks,
            'target_data': tgt_pks
        })
        
        # Foreign Keys
        print()
        print_info("Checking Foreign Keys...")
        fk_query = f"""
            SELECT c.owner, c.table_name, c.constraint_name,
                   r.owner AS ref_owner, r.table_name AS ref_table
            FROM dba_constraints c
            LEFT JOIN dba_constraints r ON c.r_constraint_name = r.constraint_name
            WHERE c.owner IN ('{schema_list}')
              AND c.constraint_type = 'R'
            ORDER BY c.owner, c.table_name
        """
        
        src_cols, src_fks = self.source_db.execute_query(fk_query)
        tgt_cols, tgt_fks = self.target_db.execute_query(fk_query)
        
        if src_fks == tgt_fks:
            print_success(f"Foreign Keys match ({len(src_fks)} constraints)")
            status = "PASS"
        else:
            print_error(f"Foreign Keys mismatch!")
            status = "FAIL"
        
        self.results.append({
            'category': 'Foreign Keys',
            'type': 'constraint',
            'status': status,
            'source_count': len(src_fks),
            'target_count': len(tgt_fks),
            'source_data': src_fks,
            'target_data': tgt_fks
        })
    
    def validate_indexes(self):
        """Validate indexes"""
        print_header("INDEX VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        query = f"""
            SELECT owner, table_name, index_name, index_type, uniqueness, status
            FROM dba_indexes
            WHERE owner IN ('{schema_list}')
            ORDER BY owner, table_name, index_name
        """
        
        print_info("Comparing indexes...")
        src_cols, src_indexes = self.source_db.execute_query(query)
        tgt_cols, tgt_indexes = self.target_db.execute_query(query)
        
        src_set = set(src_indexes)
        tgt_set = set(tgt_indexes)
        
        missing = src_set - tgt_set
        extra = tgt_set - src_set
        
        if src_indexes == tgt_indexes:
            print_success(f"Indexes match ({len(src_indexes)} indexes)")
            status = "PASS"
        else:
            print_error(f"Index mismatch!")
            if missing:
                print(f"  Missing in target: {len(missing)}")
                for idx in list(missing)[:5]:
                    print(f"    - {idx[0]}.{idx[2]}")
            if extra:
                print(f"  Extra in target: {len(extra)}")
            status = "FAIL"
        
        self.results.append({
            'category': 'Indexes',
            'type': 'index',
            'status': status,
            'source_count': len(src_indexes),
            'target_count': len(tgt_indexes),
            'missing_in_target': list(missing),
            'extra_in_target': list(extra),
            'source_data': src_indexes,
            'target_data': tgt_indexes
        })
    
    def validate_sequences(self):
        """Validate sequences with current values"""
        print_header("SEQUENCE VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        print_info("Comparing sequence values...")
        query = f"""
            SELECT sequence_owner, sequence_name, last_number, increment_by
            FROM dba_sequences
            WHERE sequence_owner IN ('{schema_list}')
            ORDER BY sequence_owner, sequence_name
        """
        
        src_cols, src_seqs = self.source_db.execute_query(query)
        tgt_cols, tgt_seqs = self.target_db.execute_query(query)
        
        seq_comparison = []
        for src_seq in src_seqs:
            owner, name, src_val, increment = src_seq
            tgt_seq = next((s for s in tgt_seqs if s[0] == owner and s[1] == name), None)
            
            if tgt_seq:
                tgt_val = tgt_seq[2]
                diff = tgt_val - src_val
                status = "MATCH" if diff >= 0 and diff < 1000 else "BEHIND" if diff < 0 else "AHEAD"
                
                seq_comparison.append({
                    'sequence': f"{owner}.{name}",
                    'source_value': src_val,
                    'target_value': tgt_val,
                    'difference': diff,
                    'status': status
                })
                
                if status == "BEHIND":
                    print_warning(f"  {owner}.{name}: Target is BEHIND by {abs(diff)}")
                elif status == "AHEAD":
                    print_info(f"  {owner}.{name}: Target is ahead by {diff}")
            else:
                print_error(f"  {owner}.{name}: MISSING in target")
        
        self.results.append({
            'category': 'Sequences',
            'type': 'sequence',
            'data': seq_comparison
        })
        
        print_success(f"Checked {len(seq_comparison)} sequences")
    
    def validate_database_objects(self):
        """Validate database objects: procedures, functions, triggers"""
        print_header("DATABASE OBJECTS VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        # Get object counts
        print_info("Checking stored procedures, functions, and triggers...")
        
        query = f"""
            SELECT owner, object_type, COUNT(*) as object_count,
                   SUM(CASE WHEN status = 'VALID' THEN 1 ELSE 0 END) as valid_count,
                   SUM(CASE WHEN status = 'INVALID' THEN 1 ELSE 0 END) as invalid_count
            FROM dba_objects
            WHERE owner IN ('{schema_list}')
              AND object_type IN ('PROCEDURE', 'FUNCTION', 'TRIGGER', 'PACKAGE', 'PACKAGE BODY')
            GROUP BY owner, object_type
            ORDER BY owner, object_type
        """
        
        src_cols, src_objects = self.source_db.execute_query(query)
        tgt_cols, tgt_objects = self.target_db.execute_query(query)
        
        # Compare
        src_dict = {(row[0], row[1]): row for row in src_objects}
        tgt_dict = {(row[0], row[1]): row for row in tgt_objects}
        
        all_keys = set(src_dict.keys()) | set(tgt_dict.keys())
        
        object_comparison = []
        for key in sorted(all_keys):
            owner, obj_type = key
            src_row = src_dict.get(key, (owner, obj_type, 0, 0, 0))
            tgt_row = tgt_dict.get(key, (owner, obj_type, 0, 0, 0))
            
            src_count = src_row[2]
            tgt_count = tgt_row[2]
            src_valid = src_row[3]
            tgt_valid = tgt_row[3]
            src_invalid = src_row[4]
            tgt_invalid = tgt_row[4]
            
            status = "MATCH" if src_count == tgt_count and src_valid == tgt_valid else "MISMATCH"
            
            object_comparison.append({
                'owner': owner,
                'object_type': obj_type,
                'source_count': src_count,
                'target_count': tgt_count,
                'source_valid': src_valid,
                'target_valid': tgt_valid,
                'source_invalid': src_invalid,
                'target_invalid': tgt_invalid,
                'status': status
            })
            
            if status == "MATCH":
                print_success(f"  {owner}.{obj_type}: {src_count} objects")
            else:
                print_warning(f"  {owner}.{obj_type}: Source={src_count}, Target={tgt_count}")
        
        self.results.append({
            'category': 'Database Objects',
            'type': 'db_objects',
            'data': object_comparison
        })
        
        print_success(f"Checked {len(object_comparison)} object types")
    
    def validate_active_connections(self):
        """Get list of active connections on both databases"""
        print_header("ACTIVE CONNECTIONS")
        
        print_info("Fetching active connections...")
        
        query = """
            SELECT username, machine, program, osuser, status, 
                   TO_CHAR(logon_time, 'YYYY-MM-DD HH24:MI:SS') as logon_time,
                   COUNT(*) as session_count
            FROM v$session
            WHERE username IS NOT NULL
              AND username NOT IN ('SYS', 'SYSTEM', 'DBSNMP')
            GROUP BY username, machine, program, osuser, status, logon_time
            ORDER BY username, machine
        """
        
        # Source connections
        src_cols, src_connections = self.source_db.execute_query(query)
        print(f"  SOURCE: {len(src_connections)} active connection groups")
        
        # Target connections
        tgt_cols, tgt_connections = self.target_db.execute_query(query)
        print(f"  TARGET: {len(tgt_connections)} active connection groups")
        
        self.results.append({
            'category': 'Active Connections',
            'type': 'connections',
            'source_data': src_connections,
            'target_data': tgt_connections,
            'columns': src_cols if src_cols else tgt_cols
        })
        
        print_success("Connection information captured")

    
    def generate_excel_report(self, output_file: str):
        """Generate detailed Excel report with multiple sheets"""
        print_header("GENERATING EXCEL REPORT")
        print_info("Creating Excel workbook...")
        
        wb = Workbook()
        wb.remove(wb.active)  # Remove default sheet
        
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Define styles
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        warning_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Summary sheet
        ws_summary = wb.create_sheet("Summary", 0)
        ws_summary.append(["Oracle Database Migration Validation Report"])
        ws_summary.append(["Generated", timestamp])
        ws_summary.append([])
        ws_summary.append(["Validation Category", "Status", "Details"])
        
        # Style summary header
        ws_summary['A1'].font = Font(bold=True, size=14)
        ws_summary.merge_cells('A1:C1')
        
        for cell in ws_summary[4]:
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border
        
        summary_row = 5
        
        # Process each result
        for result in self.results:
            category = result['category']
            result_type = result['type']
            
            if result_type == 'table_counts':
                # Create Table Counts sheet
                ws_tables = wb.create_sheet("Table Row Counts")
                data = result['data']
                
                # Summary in main sheet
                total = len(data)
                passed = sum(1 for t in data if t['status'] == 'PASS')
                failed = total - passed
                
                ws_summary.append([category, "COMPLETED", f"{passed}/{total} tables matched"])
                if failed > 0:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                summary_row += 1
                
                # Detailed sheet
                ws_tables.append(["Table Name", "Source Count", "Target Count", "Difference", "Status"])
                
                # Style header
                for cell in ws_tables[1]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                # Add data
                for row_data in data:
                    ws_tables.append([
                        row_data['table'],
                        row_data['source_count'],
                        row_data['target_count'],
                        row_data['difference'],
                        row_data['status']
                    ])
                    
                    row_idx = ws_tables.max_row
                    
                    # Color code status
                    if row_data['status'] == 'PASS':
                        ws_tables[f'E{row_idx}'].fill = pass_fill
                    else:
                        ws_tables[f'E{row_idx}'].fill = fail_fill
                    
                    # Color code difference
                    if row_data['difference'] != 0:
                        ws_tables[f'D{row_idx}'].fill = warning_fill
                    
                    # Apply borders
                    for cell in ws_tables[row_idx]:
                        cell.border = border
                
                # Auto-size columns
                for col in range(1, 6):
                    ws_tables.column_dimensions[get_column_letter(col)].width = 20
                
            elif result_type == 'constraint':
                # Constraints sheet
                status = result['status']
                sheet_name = category.replace(" ", "_")
                ws_constraints = wb.create_sheet(sheet_name)
                
                # Summary
                ws_summary.append([category, status, f"Source: {result['source_count']}, Target: {result['target_count']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
                
                # Header
                ws_constraints.append(["Status", status])
                ws_constraints.append(["Source Count", result['source_count']])
                ws_constraints.append(["Target Count", result['target_count']])
                ws_constraints.append([])
                
                # Missing in target
                if result.get('missing_in_target'):
                    ws_constraints.append(["Missing in Target"])
                    ws_constraints[ws_constraints.max_row][0].font = Font(bold=True)
                    ws_constraints[ws_constraints.max_row][0].fill = fail_fill
                    
                    for item in result['missing_in_target']:
                        ws_constraints.append([str(item)])
                    ws_constraints.append([])
                
                # Extra in target
                if result.get('extra_in_target'):
                    ws_constraints.append(["Extra in Target"])
                    ws_constraints[ws_constraints.max_row][0].font = Font(bold=True)
                    ws_constraints[ws_constraints.max_row][0].fill = warning_fill
                    
                    for item in result['extra_in_target']:
                        ws_constraints.append([str(item)])
                
                ws_constraints.column_dimensions['A'].width = 50
                
            elif result_type == 'sequence':
                # Sequences sheet
                ws_seq = wb.create_sheet("Sequences")
                data = result['data']
                
                ws_summary.append(["Sequences", "COMPLETED", f"{len(data)} sequences checked"])
                ws_summary[f'B{summary_row}'].fill = pass_fill
                summary_row += 1
                
                # Header
                ws_seq.append(["Sequence Name", "Source Value", "Target Value", "Difference", "Status"])
                for cell in ws_seq[1]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                # Data
                for seq in data:
                    ws_seq.append([
                        seq['sequence'],
                        seq['source_value'],
                        seq['target_value'],
                        seq['difference'],
                        seq['status']
                    ])
                    
                    row_idx = ws_seq.max_row
                    
                    # Color code
                    if seq['status'] == 'MATCH':
                        ws_seq[f'E{row_idx}'].fill = pass_fill
                    elif seq['status'] == 'BEHIND':
                        ws_seq[f'E{row_idx}'].fill = fail_fill
                    else:
                        ws_seq[f'E{row_idx}'].fill = warning_fill
                    
                    for cell in ws_seq[row_idx]:
                        cell.border = border
                
                # Auto-size
                for col in range(1, 6):
                    ws_seq.column_dimensions[get_column_letter(col)].width = 20
            
            elif result_type == 'index':
                # Indexes summary
                status = result['status']
                ws_summary.append(["Indexes", status, f"Source: {result['source_count']}, Target: {result['target_count']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
                
                # If there are missing/extra, create detailed sheet
                if result.get('missing_in_target') or result.get('extra_in_target'):
                    ws_idx = wb.create_sheet("Indexes_Detail")
                    
                    if result.get('missing_in_target'):
                        ws_idx.append(["Missing in Target"])
                        ws_idx[ws_idx.max_row][0].font = Font(bold=True)
                        ws_idx[ws_idx.max_row][0].fill = fail_fill
                        for item in result['missing_in_target']:
                            ws_idx.append([str(item)])
                        ws_idx.append([])
                    
                    if result.get('extra_in_target'):
                        ws_idx.append(["Extra in Target"])
                        ws_idx[ws_idx.max_row][0].font = Font(bold=True)
                        ws_idx[ws_idx.max_row][0].fill = warning_fill
                        for item in result['extra_in_target']:
                            ws_idx.append([str(item)])
                    
                    ws_idx.column_dimensions['A'].width = 60
            
            elif result_type == 'db_objects':
                # Database Objects sheet
                ws_objects = wb.create_sheet("Database_Objects")
                data = result['data']
                
                # Summary
                total = len(data)
                matched = sum(1 for obj in data if obj['status'] == 'MATCH')
                ws_summary.append(["Database Objects", "COMPLETED", f"{matched}/{total} object types matched"])
                if matched == total:
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = warning_fill
                summary_row += 1
                
                # Header
                ws_objects.append(["Owner", "Object Type", "Source Count", "Target Count", 
                                   "Source Valid", "Target Valid", "Source Invalid", "Target Invalid", "Status"])
                
                for cell in ws_objects[1]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                # Data
                for obj in data:
                    ws_objects.append([
                        obj['owner'],
                        obj['object_type'],
                        obj['source_count'],
                        obj['target_count'],
                        obj['source_valid'],
                        obj['target_valid'],
                        obj['source_invalid'],
                        obj['target_invalid'],
                        obj['status']
                    ])
                    
                    row_idx = ws_objects.max_row
                    
                    # Color code
                    if obj['status'] == 'MATCH':
                        ws_objects[f'I{row_idx}'].fill = pass_fill
                    else:
                        ws_objects[f'I{row_idx}'].fill = warning_fill
                    
                    # Highlight invalid counts
                    if obj['source_invalid'] > 0:
                        ws_objects[f'G{row_idx}'].fill = warning_fill
                    if obj['target_invalid'] > 0:
                        ws_objects[f'H{row_idx}'].fill = warning_fill
                    
                    for cell in ws_objects[row_idx]:
                        cell.border = border
                
                # Auto-size
                for col in range(1, 10):
                    ws_objects.column_dimensions[get_column_letter(col)].width = 18
            
            elif result_type == 'connections':
                # Active Connections sheets
                columns = result['columns']
                
                # Source connections
                ws_src_conn = wb.create_sheet("SOURCE_Connections")
                ws_src_conn.append(columns)
                
                for cell in ws_src_conn[1]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for row in result['source_data']:
                    ws_src_conn.append(list(row))
                    for cell in ws_src_conn[ws_src_conn.max_row]:
                        cell.border = border
                
                # Auto-size
                for col in range(1, len(columns) + 1):
                    ws_src_conn.column_dimensions[get_column_letter(col)].width = 20
                
                # Target connections
                ws_tgt_conn = wb.create_sheet("TARGET_Connections")
                ws_tgt_conn.append(columns)
                
                for cell in ws_tgt_conn[1]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for row in result['target_data']:
                    ws_tgt_conn.append(list(row))
                    for cell in ws_tgt_conn[ws_tgt_conn.max_row]:
                        cell.border = border
                
                # Auto-size
                for col in range(1, len(columns) + 1):
                    ws_tgt_conn.column_dimensions[get_column_letter(col)].width = 20
                
                # Summary
                ws_summary.append(["Active Connections", "INFO", 
                                  f"Source: {len(result['source_data'])} groups, Target: {len(result['target_data'])} groups"])
                ws_summary[f'B{summary_row}'].fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
                summary_row += 1
        
        # Auto-size summary columns
        ws_summary.column_dimensions['A'].width = 30
        ws_summary.column_dimensions['B'].width = 15
        ws_summary.column_dimensions['C'].width = 40
        
        # Save workbook
        wb.save(output_file)
        print_success(f"Excel report saved: {Path(output_file).absolute()}")
        print_info(f"Sheets created: {len(wb.sheetnames)}")
    
    def run(self, output_file: str):
        """Main execution"""
        if self.auto_mode:
            print_header("ENHANCED VALIDATOR - AUTO MODE (All Validations)")
        else:
            print_header("ENHANCED VALIDATOR - INTERACTIVE MODE")
        
        if not self.initialize_connections():
            return False
        
        # Run validations with confirmations (or auto-run if auto_mode)
        if self.auto_mode:
            print_info("Running all validations automatically...\n")
            self.validate_table_row_counts()
            self.validate_constraints()
            self.validate_indexes()
            self.validate_sequences()
            self.validate_database_objects()
            self.validate_active_connections()
        else:
            if ask_confirmation("Validate table row counts (actual COUNT queries)?"):
                self.validate_table_row_counts()
            
            if ask_confirmation("Validate constraints (PK, FK)?"):
                self.validate_constraints()
            
            if ask_confirmation("Validate indexes?"):
                self.validate_indexes()
            
            if ask_confirmation("Validate sequences?"):
                self.validate_sequences()
            
            if ask_confirmation("Validate database objects (procedures, functions, triggers)?"):
                self.validate_database_objects()
            
            if ask_confirmation("Capture active connections?"):
                self.validate_active_connections()
        
        # Generate report
        if self.results:
            self.generate_excel_report(output_file)
        else:
            print_warning("No validations run, no report generated")
        
        # Cleanup
        if self.source_db:
            self.source_db.close()
        if self.target_db:
            self.target_db.close()
        
        return True


def main():
    parser = argparse.ArgumentParser(description='Enhanced Oracle DB Migration Validator')
    parser.add_argument('--config', '-c', required=True, help='Config YAML file')
    parser.add_argument('--output', '-o', 
                       default=f'enhanced_report.xlsx',
                       help='Output Excel file (.xlsx)')
    parser.add_argument('--auto', '-a', action='store_true',
                       help='Auto mode: run all validations without prompts')
    
    args = parser.parse_args()
    
    try:
        with open(args.config, 'r') as f:
            config = yaml.safe_load(f)
    except Exception as e:
        print_error(f"Config error: {str(e)}")
        return 1
    
    validator = EnhancedValidator(config, auto_mode=args.auto)
    success = validator.run(args.output)
    
    return 0 if success else 1


if __name__ == "__main__":
    sys.exit(main())
