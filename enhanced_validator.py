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
    - Constraint validation (PKs, FKs, CHECK, UNIQUE)
    - Index validation
    - Sequence value comparison
    - Database object inventory (procedures, functions, triggers, packages)
    - DB Links validation
    - Synonyms validation (Public & Private)
    - Views validation (Regular & Materialized)
    - Detailed constraint validation (CHECK, UNIQUE)
    - Database size and tablespace analysis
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
import signal
import atexit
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
    
    def set_session_parameters(self, parallel_degree: int = None):
        """Set session parameters for optimization"""
        try:
            cursor = self.connection.cursor()
            
            if parallel_degree and parallel_degree > 0:
                print_info(f"Enabling parallel query (degree={parallel_degree}) for {self.name}...")
                cursor.execute(f"ALTER SESSION FORCE PARALLEL QUERY PARALLEL {parallel_degree}")
                cursor.execute(f"ALTER SESSION FORCE PARALLEL DML PARALLEL {parallel_degree}")
                print_success(f"Parallel execution enabled for {self.name}")
            
            cursor.close()
            return True
        except Exception as e:
            print_warning(f"Could not set session parameters for {self.name}: {str(e)}")
            return False
    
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
        
        # Register signal handler for graceful shutdown
        signal.signal(signal.SIGINT, self._signal_handler)
        signal.signal(signal.SIGTERM, self._signal_handler)
        
        # Register cleanup on exit
        atexit.register(self._cleanup)
    
    def _signal_handler(self, signum, frame):
        """Handle Ctrl+C and other termination signals"""
        print("\n")
        print_warning("Interrupt received! Cleaning up...")
        self._cleanup()
        print_info("Database connections closed.")
        sys.exit(0)
    
    def _cleanup(self):
        """Clean up database connections"""
        if self.source_db and self.source_db.connection:
            try:
                self.source_db.connection.close()
            except:
                pass
        
        if self.target_db and self.target_db.connection:
            try:
                self.target_db.connection.close()
            except:
                pass
        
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
        
        # Enable parallel query if configured
        parallel_degree = self.config.get('parallel_degree', 0)
        if parallel_degree and parallel_degree > 0:
            print_info(f"Parallel query configured: degree={parallel_degree}\n")
            self.source_db.set_session_parameters(parallel_degree=parallel_degree)
            self.target_db.set_session_parameters(parallel_degree=parallel_degree)
            print()
        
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
        
        # Apply exclusions from config
        exclude_tables = self.config.get('exclude_tables', [])
        if exclude_tables:
            print_info(f"Applying table exclusions: {len(exclude_tables)} pattern(s)")
            original_count = len(tables)
            filtered_tables = []
            excluded_tables = []
            
            for owner, table_name in tables:
                full_name = f"{owner}.{table_name}"
                should_exclude = False
                
                # Check against each exclusion pattern
                for pattern in exclude_tables:
                    # Convert pattern to uppercase for comparison
                    pattern_upper = pattern.upper()
                    
                    # Support wildcard matching
                    if '*' in pattern_upper or '...' in pattern_upper:
                        # Convert pattern to regex-like matching
                        import re
                        pattern_regex = pattern_upper.replace('.', '\\.').replace('*', '.*').replace('...', '.*')
                        if re.match(f'^{pattern_regex}$', full_name):
                            should_exclude = True
                            break
                    else:
                        # Exact match
                        if full_name == pattern_upper or table_name == pattern_upper:
                            should_exclude = True
                            break
                
                if should_exclude:
                    excluded_tables.append(full_name)
                else:
                    filtered_tables.append((owner, table_name))
            
            tables = filtered_tables
            
            if excluded_tables:
                print_warning(f"Excluded {len(excluded_tables)} table(s) from validation:")
                for excluded in excluded_tables[:5]:  # Show first 5
                    print(f"    - {excluded}")
                if len(excluded_tables) > 5:
                    print(f"    ... and {len(excluded_tables) - 5} more")
                print()
        
        print(f"Found {len(tables)} tables to validate\n")
        
        if not self.auto_mode:
            if not ask_confirmation(f"Run COUNT(*) on all {len(tables)} tables? (This may take time)"):
                return
        
        table_counts = []
        
        for idx, (owner, table_name) in enumerate(tables, 1):
            full_name = f"{owner}.{table_name}"
            print(f"[{idx}/{len(tables)}] Counting {full_name}...")
            
            # Track time for this table
            import time
            start_time = time.time()
            
            # Run COUNT on source
            src_query = f"SELECT COUNT(*) FROM {owner}.{table_name}"
            _, src_rows = self.source_db.execute_query(src_query)
            src_count = src_rows[0][0] if src_rows else 0
            
            # Run COUNT on target
            tgt_query = f"SELECT COUNT(*) FROM {owner}.{table_name}"
            _, tgt_rows = self.target_db.execute_query(tgt_query)
            tgt_count = tgt_rows[0][0] if tgt_rows else 0
            
            elapsed = time.time() - start_time
            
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
                print(f"  ✓ Match: {src_count:,} rows ({elapsed:.1f}s)")
            else:
                print(f"  ✗ MISMATCH - Source: {src_count:,}, Target: {tgt_count:,}, Diff: {diff:+,} ({elapsed:.1f}s)")
        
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
            SELECT sequence_owner, sequence_name, last_number, increment_by,
                   min_value, max_value, cache_size, cycle_flag
            FROM dba_sequences
            WHERE sequence_owner IN ('{schema_list}')
            ORDER BY sequence_owner, sequence_name
        """
        
        src_cols, src_seqs = self.source_db.execute_query(query)
        tgt_cols, tgt_seqs = self.target_db.execute_query(query)
        
        seq_comparison = []
        alter_scripts = []
        
        for src_seq in src_seqs:
            owner, name, src_val, increment, min_val, max_val, cache_size, cycle_flag = src_seq
            tgt_seq = next((s for s in tgt_seqs if s[0] == owner and s[1] == name), None)
            
            if tgt_seq:
                tgt_val = tgt_seq[2]
                diff = tgt_val - src_val
                status = "MATCH" if diff >= 0 and diff < 1000 else "BEHIND" if diff < 0 else "AHEAD"
                
                # Generate ALTER script for sequences that are behind
                alter_script = None
                if status == "BEHIND":
                    # Target needs to be updated to match or exceed source value
                    new_value = src_val + increment  # Set to next value after source
                    alter_script = f"ALTER SEQUENCE {owner}.{name} RESTART START WITH {new_value};"
                    alter_scripts.append({
                        'sequence': f"{owner}.{name}",
                        'current_target_value': tgt_val,
                        'recommended_value': new_value,
                        'alter_script': alter_script
                    })
                
                seq_comparison.append({
                    'sequence': f"{owner}.{name}",
                    'source_value': src_val,
                    'target_value': tgt_val,
                    'difference': diff,
                    'status': status,
                    'alter_script': alter_script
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
            'data': seq_comparison,
            'alter_scripts': alter_scripts
        })
        
        if alter_scripts:
            print_warning(f"Generated {len(alter_scripts)} ALTER scripts for lagging sequences")
        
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
    
    def validate_database_size(self):
        """Compare database size and tablespace usage"""
        print_header("DATABASE SIZE VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        print_info("Calculating database sizes...")
        
        # Schema size query
        size_query = f"""
            SELECT owner,
                   ROUND(SUM(bytes)/1024/1024/1024, 2) AS size_gb,
                   COUNT(DISTINCT segment_name) AS segment_count,
                   COUNT(DISTINCT segment_type) AS segment_types
            FROM dba_segments
            WHERE owner IN ('{schema_list}')
            GROUP BY owner
            ORDER BY owner
        """
        
        src_cols, src_sizes = self.source_db.execute_query(size_query)
        tgt_cols, tgt_sizes = self.target_db.execute_query(size_query)
        
        # If dba_segments fails, try user_segments
        if not src_sizes:
            print_info("Trying user_segments...")
            size_query = """
                SELECT USER AS owner,
                       ROUND(SUM(bytes)/1024/1024/1024, 2) AS size_gb,
                       COUNT(DISTINCT segment_name) AS segment_count,
                       COUNT(DISTINCT segment_type) AS segment_types
                FROM user_segments
                GROUP BY USER
            """
            src_cols, src_sizes = self.source_db.execute_query(size_query)
            tgt_cols, tgt_sizes = self.target_db.execute_query(size_query)
        
        size_comparison = []
        for src_row in src_sizes:
            owner = src_row[0]
            src_size = src_row[1]
            src_segments = src_row[2]
            
            tgt_row = next((r for r in tgt_sizes if r[0] == owner), None)
            if tgt_row:
                tgt_size = tgt_row[1]
                tgt_segments = tgt_row[2]
                diff_gb = tgt_size - src_size
                diff_pct = (diff_gb / src_size * 100) if src_size > 0 else 0
                
                size_comparison.append({
                    'schema': owner,
                    'source_size_gb': src_size,
                    'target_size_gb': tgt_size,
                    'difference_gb': diff_gb,
                    'difference_pct': diff_pct,
                    'source_segments': src_segments,
                    'target_segments': tgt_segments
                })
                
                print(f"  {owner}: Source={src_size:.2f}GB, Target={tgt_size:.2f}GB, Diff={diff_gb:+.2f}GB")
            else:
                print_error(f"  {owner}: Missing in target")
        
        # Tablespace usage
        print()
        print_info("Checking tablespace usage...")
        
        tablespace_query = """
            SELECT tablespace_name,
                   ROUND(SUM(bytes)/1024/1024/1024, 2) AS size_gb,
                   COUNT(*) AS file_count
            FROM dba_data_files
            GROUP BY tablespace_name
            ORDER BY tablespace_name
        """
        
        src_ts_cols, src_tablespaces = self.source_db.execute_query(tablespace_query)
        tgt_ts_cols, tgt_tablespaces = self.target_db.execute_query(tablespace_query)
        
        self.results.append({
            'category': 'Database Size',
            'type': 'db_size',
            'schema_sizes': size_comparison,
            'source_tablespaces': src_tablespaces,
            'target_tablespaces': tgt_tablespaces
        })
        
        print_success(f"Size comparison complete for {len(size_comparison)} schemas")
    
    def validate_triggers_detailed(self):
        """Detailed trigger comparison - show each source trigger with its status in target"""
        print_header("DETAILED TRIGGER VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        print_info("Comparing triggers in detail...")
        
        query = f"""
            SELECT owner, trigger_name, table_name, triggering_event, 
                   trigger_type, status
            FROM dba_triggers
            WHERE owner IN ('{schema_list}')
            ORDER BY owner, table_name, trigger_name
        """
        
        src_cols, src_triggers = self.source_db.execute_query(query)
        tgt_cols, tgt_triggers = self.target_db.execute_query(query)
        
        # Create dictionaries for easier lookup
        # Key: (owner, trigger_name, table_name)
        src_dict = {}
        for trigger in src_triggers:
            key = (trigger[0], trigger[1], trigger[2])  # owner, trigger_name, table_name
            src_dict[key] = {
                'owner': trigger[0],
                'trigger_name': trigger[1],
                'table_name': trigger[2],
                'triggering_event': trigger[3],
                'trigger_type': trigger[4],
                'source_status': trigger[5]
            }
        
        tgt_dict = {}
        for trigger in tgt_triggers:
            key = (trigger[0], trigger[1], trigger[2])
            tgt_dict[key] = {
                'owner': trigger[0],
                'trigger_name': trigger[1],
                'table_name': trigger[2],
                'triggering_event': trigger[3],
                'trigger_type': trigger[4],
                'target_status': trigger[5]
            }
        
        # Build comparison data
        trigger_comparison = []
        missing_count = 0
        status_mismatch_count = 0
        match_count = 0
        alter_scripts = []
        
        for key, src_trigger in sorted(src_dict.items()):
            tgt_trigger = tgt_dict.get(key)
            
            alter_script = None
            
            if tgt_trigger:
                # Trigger exists in both
                if src_trigger['source_status'] == tgt_trigger['target_status']:
                    comparison_status = 'MATCH'
                    match_count += 1
                else:
                    comparison_status = 'STATUS_MISMATCH'
                    status_mismatch_count += 1
                    
                    # Generate ALTER script to fix status mismatch
                    owner = src_trigger['owner']
                    trigger_name = src_trigger['trigger_name']
                    
                    if src_trigger['source_status'] == 'ENABLED':
                        alter_script = f"ALTER TRIGGER {owner}.{trigger_name} ENABLE;"
                    else:
                        alter_script = f"ALTER TRIGGER {owner}.{trigger_name} DISABLE;"
                    
                    alter_scripts.append({
                        'owner': owner,
                        'trigger_name': trigger_name,
                        'table_name': src_trigger['table_name'],
                        'source_status': src_trigger['source_status'],
                        'target_status': tgt_trigger['target_status'],
                        'alter_script': alter_script
                    })
                
                trigger_comparison.append({
                    'owner': src_trigger['owner'],
                    'trigger_name': src_trigger['trigger_name'],
                    'table_name': src_trigger['table_name'],
                    'triggering_event': src_trigger['triggering_event'],
                    'trigger_type': src_trigger['trigger_type'],
                    'source_status': src_trigger['source_status'],
                    'target_status': tgt_trigger['target_status'],
                    'comparison_status': comparison_status,
                    'alter_script': alter_script
                })
            else:
                # Trigger missing in target
                missing_count += 1
                trigger_comparison.append({
                    'owner': src_trigger['owner'],
                    'trigger_name': src_trigger['trigger_name'],
                    'table_name': src_trigger['table_name'],
                    'triggering_event': src_trigger['triggering_event'],
                    'trigger_type': src_trigger['trigger_type'],
                    'source_status': src_trigger['source_status'],
                    'target_status': 'MISSING',
                    'comparison_status': 'MISSING_IN_TARGET',
                    'alter_script': None
                })
        
        # Check for extra triggers in target (not in source)
        extra_in_target = []
        for key, tgt_trigger in tgt_dict.items():
            if key not in src_dict:
                extra_in_target.append({
                    'owner': tgt_trigger['owner'],
                    'trigger_name': tgt_trigger['trigger_name'],
                    'table_name': tgt_trigger['table_name'],
                    'triggering_event': tgt_trigger['triggering_event'],
                    'trigger_type': tgt_trigger['trigger_type'],
                    'target_status': tgt_trigger['target_status']
                })
        
        print(f"  SOURCE: {len(src_triggers)} triggers")
        print(f"  TARGET: {len(tgt_triggers)} triggers")
        print(f"  MATCHED: {match_count}")
        
        if missing_count > 0:
            print_error(f"  Missing in target: {missing_count}")
        if status_mismatch_count > 0:
            print_warning(f"  Status mismatch: {status_mismatch_count}")
        if len(extra_in_target) > 0:
            print_warning(f"  Extra in target: {len(extra_in_target)}")
        
        if missing_count == 0 and status_mismatch_count == 0 and len(extra_in_target) == 0:
            print_success("  All triggers match perfectly!")
            overall_status = "PASS"
        else:
            overall_status = "FAIL"
        
        if alter_scripts:
            print_warning(f"Generated {len(alter_scripts)} ALTER scripts for trigger status mismatches")
        
        self.results.append({
            'category': 'Triggers (Detailed)',
            'type': 'triggers_detailed',
            'status': overall_status,
            'source_count': len(src_triggers),
            'target_count': len(tgt_triggers),
            'trigger_comparison': trigger_comparison,
            'extra_in_target': extra_in_target,
            'match_count': match_count,
            'missing_count': missing_count,
            'status_mismatch_count': status_mismatch_count,
            'alter_scripts': alter_scripts
        })
        
        print_success("Trigger validation complete")
    
    def validate_db_links(self):
        """Validate database links"""
        print_header("DATABASE LINKS VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        print_info("Comparing database links...")
        
        # Try dba_db_links first
        query = f"""
            SELECT owner, db_link, username, host
            FROM dba_db_links
            WHERE owner IN ('{schema_list}') OR owner = 'PUBLIC'
            ORDER BY owner, db_link
        """
        
        src_cols, src_links = self.source_db.execute_query(query)
        tgt_cols, tgt_links = self.target_db.execute_query(query)
        
        # If dba_db_links failed, try all_db_links
        if not src_cols:
            print_info("Trying all_db_links view...")
            query = """
                SELECT owner, db_link, username, host
                FROM all_db_links
                ORDER BY owner, db_link
            """
            src_cols, src_links = self.source_db.execute_query(query)
            tgt_cols, tgt_links = self.target_db.execute_query(query)
        
        if not src_cols:
            print_warning("No DB links found or insufficient privileges")
            return
        
        # Create dictionaries for comparison
        src_dict = {(row[0], row[1]): {'owner': row[0], 'db_link': row[1], 
                                        'username': row[2], 'host': row[3]} 
                    for row in src_links}
        tgt_dict = {(row[0], row[1]): {'owner': row[0], 'db_link': row[1], 
                                        'username': row[2], 'host': row[3]} 
                    for row in tgt_links}
        
        link_comparison = []
        missing_count = 0
        mismatch_count = 0
        match_count = 0
        
        for key, src_link in sorted(src_dict.items()):
            tgt_link = tgt_dict.get(key)
            
            if tgt_link:
                # Check if configuration matches
                if (src_link['username'] == tgt_link['username'] and 
                    src_link['host'] == tgt_link['host']):
                    status = 'MATCH'
                    match_count += 1
                else:
                    status = 'CONFIG_MISMATCH'
                    mismatch_count += 1
                
                link_comparison.append({
                    'owner': src_link['owner'],
                    'db_link': src_link['db_link'],
                    'source_username': src_link['username'],
                    'target_username': tgt_link['username'],
                    'source_host': src_link['host'],
                    'target_host': tgt_link['host'],
                    'status': status
                })
            else:
                missing_count += 1
                link_comparison.append({
                    'owner': src_link['owner'],
                    'db_link': src_link['db_link'],
                    'source_username': src_link['username'],
                    'target_username': 'MISSING',
                    'source_host': src_link['host'],
                    'target_host': 'MISSING',
                    'status': 'MISSING_IN_TARGET'
                })
        
        # Check for extra links in target
        extra_in_target = []
        for key, tgt_link in tgt_dict.items():
            if key not in src_dict:
                extra_in_target.append(tgt_link)
        
        print(f"  SOURCE: {len(src_links)} DB links")
        print(f"  TARGET: {len(tgt_links)} DB links")
        print(f"  MATCHED: {match_count}")
        
        if missing_count > 0:
            print_error(f"  Missing in target: {missing_count}")
        if mismatch_count > 0:
            print_warning(f"  Configuration mismatch: {mismatch_count}")
        if len(extra_in_target) > 0:
            print_warning(f"  Extra in target: {len(extra_in_target)}")
        
        overall_status = "PASS" if (missing_count == 0 and mismatch_count == 0 and 
                                     len(extra_in_target) == 0) else "FAIL"
        
        self.results.append({
            'category': 'DB Links',
            'type': 'db_links',
            'status': overall_status,
            'source_count': len(src_links),
            'target_count': len(tgt_links),
            'link_comparison': link_comparison,
            'extra_in_target': extra_in_target,
            'match_count': match_count,
            'missing_count': missing_count,
            'mismatch_count': mismatch_count
        })
        
        print_success("DB Links validation complete")
    
    def validate_synonyms(self):
        """Validate public and private synonyms"""
        print_header("SYNONYMS VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        print_info("Comparing synonyms...")
        
        # Query for synonyms
        query = f"""
            SELECT owner, synonym_name, table_owner, table_name, db_link
            FROM dba_synonyms
            WHERE owner IN ('{schema_list}', 'PUBLIC')
            ORDER BY owner, synonym_name
        """
        
        src_cols, src_syns = self.source_db.execute_query(query)
        tgt_cols, tgt_syns = self.target_db.execute_query(query)
        
        # Fallback to all_synonyms
        if not src_cols:
            print_info("Trying all_synonyms view...")
            query = """
                SELECT owner, synonym_name, table_owner, table_name, db_link
                FROM all_synonyms
                ORDER BY owner, synonym_name
            """
            src_cols, src_syns = self.source_db.execute_query(query)
            tgt_cols, tgt_syns = self.target_db.execute_query(query)
        
        if not src_cols:
            print_warning("No synonyms found or insufficient privileges")
            return
        
        # Create dictionaries
        src_dict = {(row[0], row[1]): {
            'owner': row[0], 'synonym_name': row[1], 
            'table_owner': row[2], 'table_name': row[3], 'db_link': row[4]
        } for row in src_syns}
        
        tgt_dict = {(row[0], row[1]): {
            'owner': row[0], 'synonym_name': row[1], 
            'table_owner': row[2], 'table_name': row[3], 'db_link': row[4]
        } for row in tgt_syns}
        
        synonym_comparison = []
        missing_count = 0
        mismatch_count = 0
        match_count = 0
        
        for key, src_syn in sorted(src_dict.items()):
            tgt_syn = tgt_dict.get(key)
            
            if tgt_syn:
                # Check if target object matches
                if (src_syn['table_owner'] == tgt_syn['table_owner'] and
                    src_syn['table_name'] == tgt_syn['table_name'] and
                    src_syn['db_link'] == tgt_syn['db_link']):
                    status = 'MATCH'
                    match_count += 1
                else:
                    status = 'TARGET_MISMATCH'
                    mismatch_count += 1
                
                synonym_comparison.append({
                    'owner': src_syn['owner'],
                    'synonym_name': src_syn['synonym_name'],
                    'source_table_owner': src_syn['table_owner'],
                    'target_table_owner': tgt_syn['table_owner'],
                    'source_table_name': src_syn['table_name'],
                    'target_table_name': tgt_syn['table_name'],
                    'source_db_link': src_syn['db_link'] or '',
                    'target_db_link': tgt_syn['db_link'] or '',
                    'status': status
                })
            else:
                missing_count += 1
                synonym_comparison.append({
                    'owner': src_syn['owner'],
                    'synonym_name': src_syn['synonym_name'],
                    'source_table_owner': src_syn['table_owner'],
                    'target_table_owner': 'MISSING',
                    'source_table_name': src_syn['table_name'],
                    'target_table_name': 'MISSING',
                    'source_db_link': src_syn['db_link'] or '',
                    'target_db_link': 'MISSING',
                    'status': 'MISSING_IN_TARGET'
                })
        
        # Extra synonyms in target
        extra_in_target = []
        for key, tgt_syn in tgt_dict.items():
            if key not in src_dict:
                extra_in_target.append(tgt_syn)
        
        # Separate public vs private
        public_count = sum(1 for s in synonym_comparison if s['owner'] == 'PUBLIC')
        private_count = len(synonym_comparison) - public_count
        
        print(f"  SOURCE: {len(src_syns)} synonyms (Public: {sum(1 for s in src_syns if s[0] == 'PUBLIC')}, Private: {sum(1 for s in src_syns if s[0] != 'PUBLIC')})")
        print(f"  TARGET: {len(tgt_syns)} synonyms")
        print(f"  MATCHED: {match_count}")
        
        if missing_count > 0:
            print_error(f"  Missing in target: {missing_count}")
        if mismatch_count > 0:
            print_warning(f"  Target object mismatch: {mismatch_count}")
        if len(extra_in_target) > 0:
            print_warning(f"  Extra in target: {len(extra_in_target)}")
        
        overall_status = "PASS" if (missing_count == 0 and mismatch_count == 0 and 
                                     len(extra_in_target) == 0) else "FAIL"
        
        self.results.append({
            'category': 'Synonyms',
            'type': 'synonyms',
            'status': overall_status,
            'source_count': len(src_syns),
            'target_count': len(tgt_syns),
            'synonym_comparison': synonym_comparison,
            'extra_in_target': extra_in_target,
            'match_count': match_count,
            'missing_count': missing_count,
            'mismatch_count': mismatch_count,
            'public_count': public_count,
            'private_count': private_count
        })
        
        print_success("Synonyms validation complete")
    
    def validate_views(self):
        """Validate regular views and materialized views"""
        print_header("VIEWS VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        # Regular Views
        print_info("Comparing regular views...")
        
        view_query = f"""
            SELECT owner, view_name, text_length, 
                   CASE WHEN text_length > 0 THEN 'VALID' ELSE 'INVALID' END as status
            FROM dba_views
            WHERE owner IN ('{schema_list}')
            ORDER BY owner, view_name
        """
        
        src_cols, src_views = self.source_db.execute_query(view_query)
        tgt_cols, tgt_views = self.target_db.execute_query(view_query)
        
        # Fallback to all_views
        if not src_cols:
            print_info("Trying all_views...")
            view_query = """
                SELECT owner, view_name, text_length,
                       CASE WHEN text_length > 0 THEN 'VALID' ELSE 'INVALID' END as status
                FROM all_views
                ORDER BY owner, view_name
            """
            src_cols, src_views = self.source_db.execute_query(view_query)
            tgt_cols, tgt_views = self.target_db.execute_query(view_query)
        
        view_comparison = []
        if src_cols:
            src_view_dict = {(row[0], row[1]): row for row in src_views}
            tgt_view_dict = {(row[0], row[1]): row for row in tgt_views}
            
            for key, src_view in sorted(src_view_dict.items()):
                tgt_view = tgt_view_dict.get(key)
                
                if tgt_view:
                    status = 'MATCH' if src_view[3] == tgt_view[3] else 'STATUS_MISMATCH'
                else:
                    status = 'MISSING_IN_TARGET'
                    tgt_view = (src_view[0], src_view[1], 0, 'MISSING')
                
                view_comparison.append({
                    'owner': src_view[0],
                    'view_name': src_view[1],
                    'source_status': src_view[3],
                    'target_status': tgt_view[3],
                    'status': status
                })
            
            # Extra views in target
            extra_views = [{'owner': v[0], 'view_name': v[1], 'status': v[3]} 
                          for k, v in tgt_view_dict.items() if k not in src_view_dict]
        else:
            extra_views = []
        
        # Materialized Views
        print()
        print_info("Comparing materialized views...")
        
        mview_query = f"""
            SELECT owner, mview_name, refresh_mode, refresh_method, 
                   build_mode, fast_refreshable, last_refresh_date
            FROM dba_mviews
            WHERE owner IN ('{schema_list}')
            ORDER BY owner, mview_name
        """
        
        src_mv_cols, src_mviews = self.source_db.execute_query(mview_query)
        tgt_mv_cols, tgt_mviews = self.target_db.execute_query(mview_query)
        
        # Fallback to all_mviews
        if not src_mv_cols:
            print_info("Trying all_mviews...")
            mview_query = """
                SELECT owner, mview_name, refresh_mode, refresh_method,
                       build_mode, fast_refreshable, last_refresh_date
                FROM all_mviews
                ORDER BY owner, mview_name
            """
            src_mv_cols, src_mviews = self.source_db.execute_query(mview_query)
            tgt_mv_cols, tgt_mviews = self.target_db.execute_query(mview_query)
        
        mview_comparison = []
        if src_mv_cols:
            src_mv_dict = {(row[0], row[1]): row for row in src_mviews}
            tgt_mv_dict = {(row[0], row[1]): row for row in tgt_mviews}
            
            for key, src_mv in sorted(src_mv_dict.items()):
                tgt_mv = tgt_mv_dict.get(key)
                
                if tgt_mv:
                    # Compare refresh settings
                    if (src_mv[2] == tgt_mv[2] and src_mv[3] == tgt_mv[3]):
                        status = 'MATCH'
                    else:
                        status = 'CONFIG_MISMATCH'
                else:
                    status = 'MISSING_IN_TARGET'
                    tgt_mv = (src_mv[0], src_mv[1], 'MISSING', 'MISSING', 'MISSING', 'MISSING', None)
                
                mview_comparison.append({
                    'owner': src_mv[0],
                    'mview_name': src_mv[1],
                    'source_refresh_mode': src_mv[2],
                    'target_refresh_mode': tgt_mv[2],
                    'source_refresh_method': src_mv[3],
                    'target_refresh_method': tgt_mv[3],
                    'source_fast_refreshable': src_mv[5],
                    'target_fast_refreshable': tgt_mv[5],
                    'status': status
                })
            
            extra_mviews = [{'owner': v[0], 'mview_name': v[1]} 
                           for k, v in tgt_mv_dict.items() if k not in src_mv_dict]
        else:
            extra_mviews = []
        
        print(f"  Regular Views - Source: {len(src_views) if src_cols else 0}, Target: {len(tgt_views) if tgt_cols else 0}")
        print(f"  Materialized Views - Source: {len(src_mviews) if src_mv_cols else 0}, Target: {len(tgt_mviews) if tgt_mv_cols else 0}")
        
        view_match = sum(1 for v in view_comparison if v['status'] == 'MATCH')
        view_missing = sum(1 for v in view_comparison if v['status'] == 'MISSING_IN_TARGET')
        mview_match = sum(1 for v in mview_comparison if v['status'] == 'MATCH')
        mview_missing = sum(1 for v in mview_comparison if v['status'] == 'MISSING_IN_TARGET')
        
        if view_missing > 0 or mview_missing > 0:
            print_error(f"  Missing views: {view_missing}, Missing mviews: {mview_missing}")
        
        overall_status = "PASS" if (view_missing == 0 and mview_missing == 0 and 
                                     len(extra_views) == 0 and len(extra_mviews) == 0) else "FAIL"
        
        self.results.append({
            'category': 'Views',
            'type': 'views',
            'status': overall_status,
            'view_comparison': view_comparison,
            'mview_comparison': mview_comparison,
            'extra_views': extra_views,
            'extra_mviews': extra_mviews,
            'view_match_count': view_match,
            'mview_match_count': mview_match
        })
        
        print_success("Views validation complete")
    
    def validate_constraints_detailed(self):
        """Validate CHECK, UNIQUE, and NOT NULL constraints"""
        print_header("DETAILED CONSTRAINTS VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        # Check Constraints
        print_info("Comparing CHECK constraints...")
        check_query = f"""
            SELECT c.owner, c.table_name, c.constraint_name, 
                   c.status, c.search_condition
            FROM dba_constraints c
            WHERE c.owner IN ('{schema_list}')
              AND c.constraint_type = 'C'
              AND c.constraint_name NOT LIKE 'SYS_%'
            ORDER BY c.owner, c.table_name, c.constraint_name
        """
        
        src_cols, src_checks = self.source_db.execute_query(check_query)
        tgt_cols, tgt_checks = self.target_db.execute_query(check_query)
        
        check_comparison = []
        if src_cols:
            src_check_dict = {(row[0], row[1], row[2]): row for row in src_checks}
            tgt_check_dict = {(row[0], row[1], row[2]): row for row in tgt_checks}
            
            for key, src_check in sorted(src_check_dict.items()):
                tgt_check = tgt_check_dict.get(key)
                
                if tgt_check:
                    status = 'MATCH' if src_check[3] == tgt_check[3] else 'STATUS_MISMATCH'
                else:
                    status = 'MISSING_IN_TARGET'
                    tgt_check = (src_check[0], src_check[1], src_check[2], 'MISSING', '')
                
                check_comparison.append({
                    'owner': src_check[0],
                    'table_name': src_check[1],
                    'constraint_name': src_check[2],
                    'source_status': src_check[3],
                    'target_status': tgt_check[3],
                    'search_condition': str(src_check[4])[:100] if src_check[4] else '',
                    'status': status
                })
        
        # Unique Constraints
        print()
        print_info("Comparing UNIQUE constraints...")
        unique_query = f"""
            SELECT c.owner, c.table_name, c.constraint_name, c.status
            FROM dba_constraints c
            WHERE c.owner IN ('{schema_list}')
              AND c.constraint_type = 'U'
            ORDER BY c.owner, c.table_name, c.constraint_name
        """
        
        src_cols, src_uniques = self.source_db.execute_query(unique_query)
        tgt_cols, tgt_uniques = self.target_db.execute_query(unique_query)
        
        unique_comparison = []
        if src_cols:
            src_unique_dict = {(row[0], row[1], row[2]): row for row in src_uniques}
            tgt_unique_dict = {(row[0], row[1], row[2]): row for row in tgt_uniques}
            
            for key, src_unique in sorted(src_unique_dict.items()):
                tgt_unique = tgt_unique_dict.get(key)
                
                if tgt_unique:
                    status = 'MATCH' if src_unique[3] == tgt_unique[3] else 'STATUS_MISMATCH'
                else:
                    status = 'MISSING_IN_TARGET'
                    tgt_unique = (src_unique[0], src_unique[1], src_unique[2], 'MISSING')
                
                unique_comparison.append({
                    'owner': src_unique[0],
                    'table_name': src_unique[1],
                    'constraint_name': src_unique[2],
                    'source_status': src_unique[3],
                    'target_status': tgt_unique[3],
                    'status': status
                })
        
        print(f"  CHECK Constraints - Source: {len(src_checks) if src_cols else 0}, Target: {len(tgt_checks) if tgt_cols else 0}")
        print(f"  UNIQUE Constraints - Source: {len(src_uniques) if src_cols else 0}, Target: {len(tgt_uniques) if tgt_cols else 0}")
        
        check_missing = sum(1 for c in check_comparison if c['status'] == 'MISSING_IN_TARGET')
        unique_missing = sum(1 for c in unique_comparison if c['status'] == 'MISSING_IN_TARGET')
        
        if check_missing > 0 or unique_missing > 0:
            print_error(f"  Missing CHECK: {check_missing}, Missing UNIQUE: {unique_missing}")
        
        overall_status = "PASS" if (check_missing == 0 and unique_missing == 0) else "FAIL"
        
        self.results.append({
            'category': 'Detailed Constraints',
            'type': 'constraints_detailed',
            'status': overall_status,
            'check_comparison': check_comparison,
            'unique_comparison': unique_comparison,
            'check_missing': check_missing,
            'unique_missing': unique_missing
        })
        
        print_success("Detailed constraints validation complete")
    
    def validate_partitions(self):
        """Validate table partitions"""
        print_header("TABLE PARTITIONS VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        print_info("Comparing table partitions...")
        
        # Query for partitioned tables and their partitions
        partition_query = f"""
            SELECT table_owner, table_name, partition_name, 
                   high_value, tablespace_name, partition_position
            FROM dba_tab_partitions
            WHERE table_owner IN ('{schema_list}')
            ORDER BY table_owner, table_name, partition_position
        """
        
        src_cols, src_partitions = self.source_db.execute_query(partition_query)
        tgt_cols, tgt_partitions = self.target_db.execute_query(partition_query)
        
        # Fallback to all_tab_partitions
        if not src_cols:
            print_info("Trying all_tab_partitions view...")
            partition_query = """
                SELECT table_owner, table_name, partition_name,
                       high_value, tablespace_name, partition_position
                FROM all_tab_partitions
                ORDER BY table_owner, table_name, partition_position
            """
            src_cols, src_partitions = self.source_db.execute_query(partition_query)
            tgt_cols, tgt_partitions = self.target_db.execute_query(partition_query)
        
        if not src_cols:
            print_warning("No partitioned tables found or insufficient privileges")
            return
        
        # Create dictionaries
        src_dict = {(row[0], row[1], row[2]): {
            'table_owner': row[0], 'table_name': row[1], 'partition_name': row[2],
            'high_value': str(row[3])[:100] if row[3] else '', 
            'tablespace_name': row[4], 'partition_position': row[5]
        } for row in src_partitions}
        
        tgt_dict = {(row[0], row[1], row[2]): {
            'table_owner': row[0], 'table_name': row[1], 'partition_name': row[2],
            'high_value': str(row[3])[:100] if row[3] else '',
            'tablespace_name': row[4], 'partition_position': row[5]
        } for row in tgt_partitions}
        
        partition_comparison = []
        missing_count = 0
        mismatch_count = 0
        match_count = 0
        
        for key, src_part in sorted(src_dict.items()):
            tgt_part = tgt_dict.get(key)
            
            if tgt_part:
                # Check if configuration matches
                if (src_part['high_value'] == tgt_part['high_value'] and
                    src_part['partition_position'] == tgt_part['partition_position']):
                    status = 'MATCH'
                    match_count += 1
                else:
                    status = 'CONFIG_MISMATCH'
                    mismatch_count += 1
                
                partition_comparison.append({
                    'table_owner': src_part['table_owner'],
                    'table_name': src_part['table_name'],
                    'partition_name': src_part['partition_name'],
                    'source_high_value': src_part['high_value'],
                    'target_high_value': tgt_part['high_value'],
                    'source_tablespace': src_part['tablespace_name'],
                    'target_tablespace': tgt_part['tablespace_name'],
                    'status': status
                })
            else:
                missing_count += 1
                partition_comparison.append({
                    'table_owner': src_part['table_owner'],
                    'table_name': src_part['table_name'],
                    'partition_name': src_part['partition_name'],
                    'source_high_value': src_part['high_value'],
                    'target_high_value': 'MISSING',
                    'source_tablespace': src_part['tablespace_name'],
                    'target_tablespace': 'MISSING',
                    'status': 'MISSING_IN_TARGET'
                })
        
        # Count partitioned tables
        src_tables = len(set((p['table_owner'], p['table_name']) for p in src_dict.values()))
        tgt_tables = len(set((row[0], row[1]) for row in tgt_partitions))
        
        print(f"  SOURCE: {len(src_partitions)} partitions across {src_tables} tables")
        print(f"  TARGET: {len(tgt_partitions)} partitions across {tgt_tables} tables")
        print(f"  MATCHED: {match_count}")
        
        if missing_count > 0:
            print_error(f"  Missing in target: {missing_count}")
        if mismatch_count > 0:
            print_warning(f"  Configuration mismatch: {mismatch_count}")
        
        overall_status = "PASS" if (missing_count == 0 and mismatch_count == 0) else "FAIL"
        
        self.results.append({
            'category': 'Table Partitions',
            'type': 'partitions',
            'status': overall_status,
            'source_count': len(src_partitions),
            'target_count': len(tgt_partitions),
            'source_tables': src_tables,
            'target_tables': tgt_tables,
            'partition_comparison': partition_comparison,
            'match_count': match_count,
            'missing_count': missing_count,
            'mismatch_count': mismatch_count
        })
        
        print_success("Partitions validation complete")
    
    def validate_scheduler_jobs(self):
        """Validate DBMS_SCHEDULER jobs"""
        print_header("SCHEDULER JOBS VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        print_info("Comparing scheduler jobs...")
        
        # Query for scheduler jobs
        job_query = f"""
            SELECT owner, job_name, job_type, job_action,
                   schedule_type, enabled, state, last_start_date
            FROM dba_scheduler_jobs
            WHERE owner IN ('{schema_list}')
            ORDER BY owner, job_name
        """
        
        src_cols, src_jobs = self.source_db.execute_query(job_query)
        tgt_cols, tgt_jobs = self.target_db.execute_query(job_query)
        
        # Fallback to all_scheduler_jobs
        if not src_cols:
            print_info("Trying all_scheduler_jobs view...")
            job_query = """
                SELECT owner, job_name, job_type, job_action,
                       schedule_type, enabled, state, last_start_date
                FROM all_scheduler_jobs
                ORDER BY owner, job_name
            """
            src_cols, src_jobs = self.source_db.execute_query(job_query)
            tgt_cols, tgt_jobs = self.target_db.execute_query(job_query)
        
        if not src_cols:
            print_warning("No scheduler jobs found or insufficient privileges")
            return
        
        # Create dictionaries
        src_dict = {(row[0], row[1]): {
            'owner': row[0], 'job_name': row[1], 'job_type': row[2],
            'job_action': str(row[3])[:100] if row[3] else '',
            'schedule_type': row[4], 'enabled': row[5], 'state': row[6]
        } for row in src_jobs}
        
        tgt_dict = {(row[0], row[1]): {
            'owner': row[0], 'job_name': row[1], 'job_type': row[2],
            'job_action': str(row[3])[:100] if row[3] else '',
            'schedule_type': row[4], 'enabled': row[5], 'state': row[6]
        } for row in tgt_jobs}
        
        job_comparison = []
        missing_count = 0
        disabled_count = 0
        match_count = 0
        
        for key, src_job in sorted(src_dict.items()):
            tgt_job = tgt_dict.get(key)
            
            if tgt_job:
                if src_job['enabled'] == tgt_job['enabled']:
                    status = 'MATCH'
                    match_count += 1
                else:
                    status = 'ENABLED_MISMATCH'
                    if tgt_job['enabled'] == 'FALSE':
                        disabled_count += 1
                
                job_comparison.append({
                    'owner': src_job['owner'],
                    'job_name': src_job['job_name'],
                    'job_type': src_job['job_type'],
                    'source_enabled': src_job['enabled'],
                    'target_enabled': tgt_job['enabled'],
                    'source_state': src_job['state'],
                    'target_state': tgt_job['state'],
                    'schedule_type': src_job['schedule_type'],
                    'status': status
                })
            else:
                missing_count += 1
                job_comparison.append({
                    'owner': src_job['owner'],
                    'job_name': src_job['job_name'],
                    'job_type': src_job['job_type'],
                    'source_enabled': src_job['enabled'],
                    'target_enabled': 'MISSING',
                    'source_state': src_job['state'],
                    'target_state': 'MISSING',
                    'schedule_type': src_job['schedule_type'],
                    'status': 'MISSING_IN_TARGET'
                })
        
        print(f"  SOURCE: {len(src_jobs)} scheduler jobs")
        print(f"  TARGET: {len(tgt_jobs)} scheduler jobs")
        print(f"  MATCHED: {match_count}")
        
        if missing_count > 0:
            print_error(f"  Missing in target: {missing_count}")
        if disabled_count > 0:
            print_warning(f"  Disabled in target: {disabled_count}")
        
        overall_status = "PASS" if (missing_count == 0 and disabled_count == 0) else "FAIL"
        
        self.results.append({
            'category': 'Scheduler Jobs',
            'type': 'scheduler_jobs',
            'status': overall_status,
            'source_count': len(src_jobs),
            'target_count': len(tgt_jobs),
            'job_comparison': job_comparison,
            'match_count': match_count,
            'missing_count': missing_count,
            'disabled_count': disabled_count
        })
        
        print_success("Scheduler jobs validation complete")
    
    def validate_users_roles(self):
        """Validate database users and roles"""
        print_header("USERS & ROLES VALIDATION")
        
        print_info("Comparing database users...")
        
        # Users query
        user_query = """
            SELECT username, account_status, default_tablespace,
                   temporary_tablespace, profile, created
            FROM dba_users
            WHERE username NOT IN ('SYS', 'SYSTEM', 'DBSNMP', 'SYSMAN', 'OUTLN',
                                   'APPQOSSYS', 'DBSFWUSER', 'GGSYS', 'ANONYMOUS',
                                   'CTXSYS', 'DVSYS', 'DVF', 'GSMADMIN_INTERNAL',
                                   'LBACSYS', 'MDSYS', 'OLAPSYS', 'ORDDATA', 'ORDPLUGINS',
                                   'ORDSYS', 'SI_INFORMTN_SCHEMA', 'WMSYS', 'XDB', 'XS$NULL')
            ORDER BY username
        """
        
        src_cols, src_users = self.source_db.execute_query(user_query)
        tgt_cols, tgt_users = self.target_db.execute_query(user_query)
        
        user_comparison = []
        if src_cols:
            src_user_dict = {row[0]: row for row in src_users}
            tgt_user_dict = {row[0]: row for row in tgt_users}
            
            for username, src_user in sorted(src_user_dict.items()):
                tgt_user = tgt_user_dict.get(username)
                
                if tgt_user:
                    if src_user[1] == tgt_user[1]:  # account_status
                        status = 'MATCH'
                    else:
                        status = 'STATUS_MISMATCH'
                else:
                    status = 'MISSING_IN_TARGET'
                    tgt_user = (username, 'MISSING', '', '', '', None)
                
                user_comparison.append({
                    'username': username,
                    'source_status': src_user[1],
                    'target_status': tgt_user[1],
                    'source_tablespace': src_user[2],
                    'target_tablespace': tgt_user[2],
                    'status': status
                })
        
        # Roles query
        print()
        print_info("Comparing database roles...")
        
        role_query = """
            SELECT role, password_required
            FROM dba_roles
            WHERE role NOT IN ('CONNECT', 'RESOURCE', 'DBA', 'SELECT_CATALOG_ROLE',
                               'EXECUTE_CATALOG_ROLE', 'DELETE_CATALOG_ROLE',
                               'EXP_FULL_DATABASE', 'IMP_FULL_DATABASE')
            ORDER BY role
        """
        
        src_cols, src_roles = self.source_db.execute_query(role_query)
        tgt_cols, tgt_roles = self.target_db.execute_query(role_query)
        
        role_comparison = []
        if src_cols:
            src_role_dict = {row[0]: row for row in src_roles}
            tgt_role_dict = {row[0]: row for row in tgt_roles}
            
            for rolename, src_role in sorted(src_role_dict.items()):
                tgt_role = tgt_role_dict.get(rolename)
                
                if tgt_role:
                    status = 'MATCH'
                else:
                    status = 'MISSING_IN_TARGET'
                    tgt_role = (rolename, 'MISSING')
                
                role_comparison.append({
                    'role': rolename,
                    'source_password_required': src_role[1],
                    'target_password_required': tgt_role[1],
                    'status': status
                })
        
        print(f"  Users - Source: {len(src_users) if src_cols else 0}, Target: {len(tgt_users) if tgt_cols else 0}")
        print(f"  Roles - Source: {len(src_roles) if src_cols else 0}, Target: {len(tgt_roles) if tgt_cols else 0}")
        
        user_missing = sum(1 for u in user_comparison if u['status'] == 'MISSING_IN_TARGET')
        role_missing = sum(1 for r in role_comparison if r['status'] == 'MISSING_IN_TARGET')
        
        if user_missing > 0 or role_missing > 0:
            print_error(f"  Missing users: {user_missing}, Missing roles: {role_missing}")
        
        overall_status = "PASS" if (user_missing == 0 and role_missing == 0) else "FAIL"
        
        self.results.append({
            'category': 'Users & Roles',
            'type': 'users_roles',
            'status': overall_status,
            'user_comparison': user_comparison,
            'role_comparison': role_comparison,
            'user_missing': user_missing,
            'role_missing': role_missing
        })
        
        print_success("Users & Roles validation complete")
    
    def validate_privileges(self):
        """Validate grants and privileges"""
        print_header("PRIVILEGES & GRANTS VALIDATION")
        
        schemas = self.config['schemas']
        schema_list = "','".join([s.upper() for s in schemas])
        
        # Object privileges
        print_info("Comparing object privileges...")
        
        obj_priv_query = f"""
            SELECT grantee, owner, table_name, privilege, grantable
            FROM dba_tab_privs
            WHERE owner IN ('{schema_list}')
              AND grantee NOT IN ('SYS', 'SYSTEM', 'PUBLIC')
            ORDER BY grantee, owner, table_name, privilege
        """
        
        src_cols, src_obj_privs = self.source_db.execute_query(obj_priv_query)
        tgt_cols, tgt_obj_privs = self.target_db.execute_query(obj_priv_query)
        
        obj_priv_comparison = []
        if src_cols:
            src_set = set(src_obj_privs)
            tgt_set = set(tgt_obj_privs)
            
            missing_privs = src_set - tgt_set
            extra_privs = tgt_set - src_set
            
            for priv in sorted(src_set):
                if priv in tgt_set:
                    status = 'MATCH'
                else:
                    status = 'MISSING_IN_TARGET'
                
                obj_priv_comparison.append({
                    'grantee': priv[0],
                    'owner': priv[1],
                    'object_name': priv[2],
                    'privilege': priv[3],
                    'grantable': priv[4],
                    'status': status
                })
        
        # System privileges
        print()
        print_info("Comparing system privileges...")
        
        sys_priv_query = f"""
            SELECT grantee, privilege, admin_option
            FROM dba_sys_privs
            WHERE grantee IN ('{schema_list}')
            ORDER BY grantee, privilege
        """
        
        src_cols, src_sys_privs = self.source_db.execute_query(sys_priv_query)
        tgt_cols, tgt_sys_privs = self.target_db.execute_query(sys_priv_query)
        
        sys_priv_comparison = []
        if src_cols:
            src_set = set(src_sys_privs)
            tgt_set = set(tgt_sys_privs)
            
            for priv in sorted(src_set):
                if priv in tgt_set:
                    status = 'MATCH'
                else:
                    status = 'MISSING_IN_TARGET'
                
                sys_priv_comparison.append({
                    'grantee': priv[0],
                    'privilege': priv[1],
                    'admin_option': priv[2],
                    'status': status
                })
        
        print(f"  Object Privileges - Source: {len(src_obj_privs) if src_cols else 0}, Target: {len(tgt_obj_privs) if tgt_cols else 0}")
        print(f"  System Privileges - Source: {len(src_sys_privs) if src_cols else 0}, Target: {len(tgt_sys_privs) if tgt_cols else 0}")
        
        obj_missing = sum(1 for p in obj_priv_comparison if p['status'] == 'MISSING_IN_TARGET')
        sys_missing = sum(1 for p in sys_priv_comparison if p['status'] == 'MISSING_IN_TARGET')
        
        if obj_missing > 0 or sys_missing > 0:
            print_error(f"  Missing object privileges: {obj_missing}, Missing system privileges: {sys_missing}")
        
        overall_status = "PASS" if (obj_missing == 0 and sys_missing == 0) else "FAIL"
        
        self.results.append({
            'category': 'Privileges & Grants',
            'type': 'privileges',
            'status': overall_status,
            'obj_priv_comparison': obj_priv_comparison,
            'sys_priv_comparison': sys_priv_comparison,
            'obj_missing': obj_missing,
            'sys_missing': sys_missing
        })
        
        print_success("Privileges & Grants validation complete")

    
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
                
                # Add ALTER scripts section at bottom if there are any
                alter_scripts = result.get('alter_scripts', [])
                if alter_scripts:
                    ws_seq.append([])
                    ws_seq.append([])
                    ws_seq.append(["ALTER SCRIPTS FOR TARGET DATABASE"])
                    ws_seq[ws_seq.max_row][0].font = Font(bold=True, size=12, color="FF0000")
                    ws_seq[ws_seq.max_row][0].fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                    ws_seq.merge_cells(f'A{ws_seq.max_row}:E{ws_seq.max_row}')
                    ws_seq.append([])
                    
                    # Header for ALTER scripts
                    ws_seq.append(["Sequence", "Current Target Value", "Recommended Value", "ALTER Script"])
                    for cell in ws_seq[ws_seq.max_row]:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.border = border
                    
                    # ALTER scripts data
                    for script_info in alter_scripts:
                        ws_seq.append([
                            script_info['sequence'],
                            script_info['current_target_value'],
                            script_info['recommended_value'],
                            script_info['alter_script']
                        ])
                        
                        row_idx = ws_seq.max_row
                        
                        # Highlight ALTER script cell
                        ws_seq[f'D{row_idx}'].fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
                        ws_seq[f'D{row_idx}'].font = Font(name='Courier New', size=10)
                        
                        for cell in ws_seq[row_idx]:
                            cell.border = border
                    
                    # Adjust column widths for ALTER script section
                    ws_seq.column_dimensions['D'].width = 60
                
                # Auto-size
                for col in range(1, 4):
                    ws_seq.column_dimensions[get_column_letter(col)].width = 25
                ws_seq.column_dimensions['E'].width = 15

            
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
            
            elif result_type == 'db_size':
                # Database Size sheet
                ws_size = wb.create_sheet("Database_Size")
                
                # Schema sizes
                ws_size.append(["Schema Sizes"])
                ws_size[ws_size.max_row][0].font = Font(bold=True, size=12)
                ws_size.append([])
                
                ws_size.append(["Schema", "Source Size (GB)", "Target Size (GB)", 
                               "Difference (GB)", "Difference (%)", "Source Segments", "Target Segments"])
                
                for cell in ws_size[ws_size.max_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for schema_data in result['schema_sizes']:
                    ws_size.append([
                        schema_data['schema'],
                        schema_data['source_size_gb'],
                        schema_data['target_size_gb'],
                        schema_data['difference_gb'],
                        schema_data['difference_pct'],
                        schema_data['source_segments'],
                        schema_data['target_segments']
                    ])
                    
                    row_idx = ws_size.max_row
                    
                    # Color code difference
                    if abs(schema_data['difference_pct']) < 5:
                        ws_size[f'D{row_idx}'].fill = pass_fill
                    else:
                        ws_size[f'D{row_idx}'].fill = warning_fill
                    
                    for cell in ws_size[row_idx]:
                        cell.border = border
                
                # Tablespaces
                ws_size.append([])
                ws_size.append([])
                ws_size.append(["Tablespace Usage"])
                ws_size[ws_size.max_row][0].font = Font(bold=True, size=12)
                ws_size.append([])
                
                ws_size.append(["Source Tablespaces"])
                ws_size[ws_size.max_row][0].fill = header_fill
                ws_size[ws_size.max_row][0].font = header_font
                ws_size.append(["Tablespace", "Size (GB)", "File Count"])
                
                for cell in ws_size[ws_size.max_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for ts in result['source_tablespaces']:
                    ws_size.append(list(ts))
                    for cell in ws_size[ws_size.max_row]:
                        cell.border = border
                
                ws_size.append([])
                ws_size.append(["Target Tablespaces"])
                ws_size[ws_size.max_row][0].fill = header_fill
                ws_size[ws_size.max_row][0].font = header_font
                ws_size.append(["Tablespace", "Size (GB)", "File Count"])
                
                for cell in ws_size[ws_size.max_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for ts in result['target_tablespaces']:
                    ws_size.append(list(ts))
                    for cell in ws_size[ws_size.max_row]:
                        cell.border = border
                
                # Auto-size
                for col in range(1, 8):
                    ws_size.column_dimensions[get_column_letter(col)].width = 18
                
                # Summary
                ws_summary.append(["Database Size", "COMPLETED", 
                                  f"{len(result['schema_sizes'])} schemas analyzed"])
                ws_summary[f'B{summary_row}'].fill = pass_fill
                summary_row += 1
            
            elif result_type == 'triggers_detailed':
                # Detailed Triggers sheet
                ws_triggers = wb.create_sheet("Triggers_Detailed")
                status = result['status']
                
                # Summary info
                ws_triggers.append(["Trigger Validation Summary"])
                ws_triggers[1][0].font = Font(bold=True, size=14)
                ws_triggers.merge_cells('A1:H1')
                ws_triggers.append([])
                ws_triggers.append(["Overall Status", status])
                ws_triggers.append(["Total Source Triggers", result['source_count']])
                ws_triggers.append(["Total Target Triggers", result['target_count']])
                ws_triggers.append(["Matched", result['match_count']])
                ws_triggers.append(["Missing in Target", result['missing_count']])
                ws_triggers.append(["Status Mismatch", result['status_mismatch_count']])
                ws_triggers.append(["Extra in Target", len(result['extra_in_target'])])
                ws_triggers.append([])
                
                # Color code the status
                if status == 'PASS':
                    ws_triggers['B3'].fill = pass_fill
                else:
                    ws_triggers['B3'].fill = fail_fill
                
                # Source Triggers Comparison
                ws_triggers.append(["Source Triggers - Comparison with Target"])
                ws_triggers[ws_triggers.max_row][0].font = Font(bold=True, size=12)
                ws_triggers.merge_cells(f'A{ws_triggers.max_row}:H{ws_triggers.max_row}')
                ws_triggers.append([])
                
                # Header for comparison table
                ws_triggers.append(["Owner", "Trigger Name", "Table Name", "Triggering Event", 
                                   "Trigger Type", "Source Status", "Target Status", "Comparison Status"])
                
                header_row = ws_triggers.max_row
                for cell in ws_triggers[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                # Add comparison data
                for trigger in result['trigger_comparison']:
                    ws_triggers.append([
                        trigger['owner'],
                        trigger['trigger_name'],
                        trigger['table_name'],
                        trigger['triggering_event'],
                        trigger['trigger_type'],
                        trigger['source_status'],
                        trigger['target_status'],
                        trigger['comparison_status']
                    ])
                    
                    row_idx = ws_triggers.max_row
                    
                    # Color code based on comparison status
                    if trigger['comparison_status'] == 'MATCH':
                        ws_triggers[f'H{row_idx}'].fill = pass_fill
                    elif trigger['comparison_status'] == 'MISSING_IN_TARGET':
                        ws_triggers[f'H{row_idx}'].fill = fail_fill
                        ws_triggers[f'G{row_idx}'].fill = fail_fill  # Highlight MISSING in target status
                    elif trigger['comparison_status'] == 'STATUS_MISMATCH':
                        ws_triggers[f'H{row_idx}'].fill = warning_fill
                        ws_triggers[f'F{row_idx}'].fill = warning_fill  # Highlight source status
                        ws_triggers[f'G{row_idx}'].fill = warning_fill  # Highlight target status
                    
                    # Apply borders
                    for cell in ws_triggers[row_idx]:
                        cell.border = border
                
                # Extra in Target section
                if result['extra_in_target']:
                    ws_triggers.append([])
                    ws_triggers.append([])
                    ws_triggers.append(["Extra Triggers in Target (Not in Source)"])
                    ws_triggers[ws_triggers.max_row][0].font = Font(bold=True, size=12)
                    ws_triggers[ws_triggers.max_row][0].fill = warning_fill
                    ws_triggers.merge_cells(f'A{ws_triggers.max_row}:F{ws_triggers.max_row}')
                    ws_triggers.append([])
                    
                    # Header for extra triggers
                    ws_triggers.append(["Owner", "Trigger Name", "Table Name", "Triggering Event", 
                                       "Trigger Type", "Target Status"])
                    
                    header_row = ws_triggers.max_row
                    for cell in ws_triggers[header_row]:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.border = border
                    
                    for trigger in result['extra_in_target']:
                        ws_triggers.append([
                            trigger['owner'],
                            trigger['trigger_name'],
                            trigger['table_name'],
                            trigger['triggering_event'],
                            trigger['trigger_type'],
                            trigger['target_status']
                        ])
                        
                        row_idx = ws_triggers.max_row
                        
                        # Highlight entire row as warning
                        for cell in ws_triggers[row_idx]:
                            cell.border = border
                            cell.fill = PatternFill(start_color="FFF4E6", end_color="FFF4E6", fill_type="solid")
                
                # ALTER scripts section at bottom if there are status mismatches
                alter_scripts = result.get('alter_scripts', [])
                if alter_scripts:
                    ws_triggers.append([])
                    ws_triggers.append([])
                    ws_triggers.append(["ALTER SCRIPTS FOR TARGET DATABASE - STATUS MISMATCHES"])
                    ws_triggers[ws_triggers.max_row][0].font = Font(bold=True, size=12, color="FF0000")
                    ws_triggers[ws_triggers.max_row][0].fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                    ws_triggers.merge_cells(f'A{ws_triggers.max_row}:H{ws_triggers.max_row}')
                    ws_triggers.append([])
                    
                    # Header for ALTER scripts
                    ws_triggers.append(["Owner", "Trigger Name", "Table Name", "Source Status", "Target Status", "ALTER Script"])
                    header_row = ws_triggers.max_row
                    for cell in ws_triggers[header_row]:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.border = border
                    
                    # ALTER scripts data
                    for script_info in alter_scripts:
                        ws_triggers.append([
                            script_info['owner'],
                            script_info['trigger_name'],
                            script_info['table_name'],
                            script_info['source_status'],
                            script_info['target_status'],
                            script_info['alter_script']
                        ])
                        
                        row_idx = ws_triggers.max_row
                        
                        # Highlight ALTER script cell
                        ws_triggers[f'F{row_idx}'].fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
                        ws_triggers[f'F{row_idx}'].font = Font(name='Courier New', size=10)
                        
                        # Highlight status mismatch
                        ws_triggers[f'D{row_idx}'].fill = warning_fill
                        ws_triggers[f'E{row_idx}'].fill = warning_fill
                        
                        for cell in ws_triggers[row_idx]:
                            cell.border = border
                    
                    # Adjust column width for ALTER script
                    ws_triggers.column_dimensions['F'].width = 60
                
                # Auto-size columns
                ws_triggers.column_dimensions['A'].width = 15  # Owner
                ws_triggers.column_dimensions['B'].width = 30  # Trigger Name
                ws_triggers.column_dimensions['C'].width = 25  # Table Name
                ws_triggers.column_dimensions['D'].width = 20  # Triggering Event
                ws_triggers.column_dimensions['E'].width = 20  # Trigger Type
                if not alter_scripts:  # Only set these if no ALTER scripts (otherwise already set)
                    ws_triggers.column_dimensions['F'].width = 15  # Source Status
                ws_triggers.column_dimensions['G'].width = 15  # Target Status
                ws_triggers.column_dimensions['H'].width = 20  # Comparison Status
                
                # Summary
                ws_summary.append(["Triggers (Detailed)", status, 
                                  f"Source: {result['source_count']}, Target: {result['target_count']}, Missing: {result['missing_count']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
            
            elif result_type == 'db_links':
                # DB Links sheet
                ws_links = wb.create_sheet("DB_Links")
                status = result['status']
                
                # Summary info
                ws_links.append(["DB Links Validation"])
                ws_links[1][0].font = Font(bold=True, size=14)
                ws_links.merge_cells('A1:G1')
                ws_links.append([])
                ws_links.append(["Overall Status", status])
                ws_links.append(["Source DB Links", result['source_count']])
                ws_links.append(["Target DB Links", result['target_count']])
                ws_links.append(["Matched", result['match_count']])
                ws_links.append(["Missing in Target", result['missing_count']])
                ws_links.append(["Configuration Mismatch", result['mismatch_count']])
                ws_links.append([])
                
                # Color code status
                if status == 'PASS':
                    ws_links['B3'].fill = pass_fill
                else:
                    ws_links['B3'].fill = fail_fill
                
                # Comparison table
                ws_links.append(["DB Link Comparison"])
                ws_links[ws_links.max_row][0].font = Font(bold=True, size=12)
                ws_links.merge_cells(f'A{ws_links.max_row}:G{ws_links.max_row}')
                ws_links.append([])
                
                # Header
                ws_links.append(["Owner", "DB Link", "Source Username", "Target Username",
                                "Source Host", "Target Host", "Status"])
                
                header_row = ws_links.max_row
                for cell in ws_links[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                # Data
                for link in result['link_comparison']:
                    ws_links.append([
                        link['owner'],
                        link['db_link'],
                        link['source_username'],
                        link['target_username'],
                        link['source_host'],
                        link['target_host'],
                        link['status']
                    ])
                    
                    row_idx = ws_links.max_row
                    
                    # Color code
                    if link['status'] == 'MATCH':
                        ws_links[f'G{row_idx}'].fill = pass_fill
                    elif link['status'] == 'MISSING_IN_TARGET':
                        ws_links[f'G{row_idx}'].fill = fail_fill
                    elif link['status'] == 'CONFIG_MISMATCH':
                        ws_links[f'G{row_idx}'].fill = warning_fill
                    
                    for cell in ws_links[row_idx]:
                        cell.border = border
                
                # Auto-size
                ws_links.column_dimensions['A'].width = 15
                ws_links.column_dimensions['B'].width = 25
                ws_links.column_dimensions['C'].width = 20
                ws_links.column_dimensions['D'].width = 20
                ws_links.column_dimensions['E'].width = 30
                ws_links.column_dimensions['F'].width = 30
                ws_links.column_dimensions['G'].width = 20
                
                # Summary
                ws_summary.append(["DB Links", status,
                                  f"Source: {result['source_count']}, Target: {result['target_count']}, Missing: {result['missing_count']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
            
            elif result_type == 'synonyms':
                # Synonyms sheet
                ws_syns = wb.create_sheet("Synonyms")
                status = result['status']
                
                # Summary info
                ws_syns.append(["Synonyms Validation"])
                ws_syns[1][0].font = Font(bold=True, size=14)
                ws_syns.merge_cells('A1:I1')
                ws_syns.append([])
                ws_syns.append(["Overall Status", status])
                ws_syns.append(["Source Synonyms", result['source_count']])
                ws_syns.append(["Target Synonyms", result['target_count']])
                ws_syns.append(["Public Synonyms", result['public_count']])
                ws_syns.append(["Private Synonyms", result['private_count']])
                ws_syns.append(["Matched", result['match_count']])
                ws_syns.append(["Missing in Target", result['missing_count']])
                ws_syns.append(["Target Mismatch", result['mismatch_count']])
                ws_syns.append([])
                
                # Color code
                if status == 'PASS':
                    ws_syns['B3'].fill = pass_fill
                else:
                    ws_syns['B3'].fill = fail_fill
                
                # Comparison table
                ws_syns.append(["Synonym Comparison"])
                ws_syns[ws_syns.max_row][0].font = Font(bold=True, size=12)
                ws_syns.merge_cells(f'A{ws_syns.max_row}:I{ws_syns.max_row}')
                ws_syns.append([])
                
                # Header
                ws_syns.append(["Owner", "Synonym Name", "Source Table Owner", "Target Table Owner",
                               "Source Table Name", "Target Table Name", "Source DB Link", 
                               "Target DB Link", "Status"])
                
                header_row = ws_syns.max_row
                for cell in ws_syns[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                # Data
                for syn in result['synonym_comparison']:
                    ws_syns.append([
                        syn['owner'],
                        syn['synonym_name'],
                        syn['source_table_owner'],
                        syn['target_table_owner'],
                        syn['source_table_name'],
                        syn['target_table_name'],
                        syn['source_db_link'],
                        syn['target_db_link'],
                        syn['status']
                    ])
                    
                    row_idx = ws_syns.max_row
                    
                    # Color code
                    if syn['status'] == 'MATCH':
                        ws_syns[f'I{row_idx}'].fill = pass_fill
                    elif syn['status'] == 'MISSING_IN_TARGET':
                        ws_syns[f'I{row_idx}'].fill = fail_fill
                    elif syn['status'] == 'TARGET_MISMATCH':
                        ws_syns[f'I{row_idx}'].fill = warning_fill
                    
                    for cell in ws_syns[row_idx]:
                        cell.border = border
                
                # Auto-size
                for col in range(1, 10):
                    ws_syns.column_dimensions[get_column_letter(col)].width = 20
                
                # Summary
                ws_summary.append(["Synonyms", status,
                                  f"Source: {result['source_count']}, Target: {result['target_count']}, Missing: {result['missing_count']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
            
            elif result_type == 'views':
                # Views sheet
                ws_views = wb.create_sheet("Views")
                status = result['status']
                
                # Regular Views section
                ws_views.append(["Views Validation"])
                ws_views[1][0].font = Font(bold=True, size=14)
                ws_views.merge_cells('A1:E1')
                ws_views.append([])
                ws_views.append(["Overall Status", status])
                ws_views.append([])
                
                # Color code
                if status == 'PASS':
                    ws_views['B3'].fill = pass_fill
                else:
                    ws_views['B3'].fill = fail_fill
                
                # Regular Views
                ws_views.append(["Regular Views"])
                ws_views[ws_views.max_row][0].font = Font(bold=True, size=12)
                ws_views.merge_cells(f'A{ws_views.max_row}:E{ws_views.max_row}')
                ws_views.append([])
                
                ws_views.append(["Owner", "View Name", "Source Status", "Target Status", "Status"])
                header_row = ws_views.max_row
                for cell in ws_views[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for view in result['view_comparison']:
                    ws_views.append([
                        view['owner'],
                        view['view_name'],
                        view['source_status'],
                        view['target_status'],
                        view['status']
                    ])
                    
                    row_idx = ws_views.max_row
                    
                    if view['status'] == 'MATCH':
                        ws_views[f'E{row_idx}'].fill = pass_fill
                    elif view['status'] == 'MISSING_IN_TARGET':
                        ws_views[f'E{row_idx}'].fill = fail_fill
                    else:
                        ws_views[f'E{row_idx}'].fill = warning_fill
                    
                    for cell in ws_views[row_idx]:
                        cell.border = border
                
                # Materialized Views
                ws_views.append([])
                ws_views.append([])
                ws_views.append(["Materialized Views"])
                ws_views[ws_views.max_row][0].font = Font(bold=True, size=12)
                ws_views.merge_cells(f'A{ws_views.max_row}:H{ws_views.max_row}')
                ws_views.append([])
                
                ws_views.append(["Owner", "MView Name", "Source Refresh Mode", "Target Refresh Mode",
                                "Source Refresh Method", "Target Refresh Method", 
                                "Source Fast Refreshable", "Target Fast Refreshable", "Status"])
                header_row = ws_views.max_row
                for cell in ws_views[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for mview in result['mview_comparison']:
                    ws_views.append([
                        mview['owner'],
                        mview['mview_name'],
                        mview['source_refresh_mode'],
                        mview['target_refresh_mode'],
                        mview['source_refresh_method'],
                        mview['target_refresh_method'],
                        mview['source_fast_refreshable'],
                        mview['target_fast_refreshable'],
                        mview['status']
                    ])
                    
                    row_idx = ws_views.max_row
                    
                    if mview['status'] == 'MATCH':
                        ws_views[f'I{row_idx}'].fill = pass_fill
                    elif mview['status'] == 'MISSING_IN_TARGET':
                        ws_views[f'I{row_idx}'].fill = fail_fill
                    else:
                        ws_views[f'I{row_idx}'].fill = warning_fill
                    
                    for cell in ws_views[row_idx]:
                        cell.border = border
                
                # Auto-size
                for col in range(1, 10):
                    ws_views.column_dimensions[get_column_letter(col)].width = 20
                
                # Summary
                ws_summary.append(["Views", status,
                                  f"Views: {len(result['view_comparison'])}, MViews: {len(result['mview_comparison'])}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
            
            elif result_type == 'constraints_detailed':
                # Detailed Constraints sheet
                ws_constraints = wb.create_sheet("Constraints_Detailed")
                status = result['status']
                
                # Summary
                ws_constraints.append(["Detailed Constraints Validation"])
                ws_constraints[1][0].font = Font(bold=True, size=14)
                ws_constraints.merge_cells('A1:G1')
                ws_constraints.append([])
                ws_constraints.append(["Overall Status", status])
                ws_constraints.append([])
                
                # Color code
                if status == 'PASS':
                    ws_constraints['B3'].fill = pass_fill
                else:
                    ws_constraints['B3'].fill = fail_fill
                
                # CHECK Constraints
                ws_constraints.append(["CHECK Constraints"])
                ws_constraints[ws_constraints.max_row][0].font = Font(bold=True, size=12)
                ws_constraints.merge_cells(f'A{ws_constraints.max_row}:G{ws_constraints.max_row}')
                ws_constraints.append([])
                
                ws_constraints.append(["Owner", "Table Name", "Constraint Name", "Source Status",
                                      "Target Status", "Search Condition", "Status"])
                header_row = ws_constraints.max_row
                for cell in ws_constraints[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for check in result['check_comparison']:
                    ws_constraints.append([
                        check['owner'],
                        check['table_name'],
                        check['constraint_name'],
                        check['source_status'],
                        check['target_status'],
                        check['search_condition'],
                        check['status']
                    ])
                    
                    row_idx = ws_constraints.max_row
                    
                    if check['status'] == 'MATCH':
                        ws_constraints[f'G{row_idx}'].fill = pass_fill
                    elif check['status'] == 'MISSING_IN_TARGET':
                        ws_constraints[f'G{row_idx}'].fill = fail_fill
                    else:
                        ws_constraints[f'G{row_idx}'].fill = warning_fill
                    
                    for cell in ws_constraints[row_idx]:
                        cell.border = border
                
                # UNIQUE Constraints
                ws_constraints.append([])
                ws_constraints.append([])
                ws_constraints.append(["UNIQUE Constraints"])
                ws_constraints[ws_constraints.max_row][0].font = Font(bold=True, size=12)
                ws_constraints.merge_cells(f'A{ws_constraints.max_row}:F{ws_constraints.max_row}')
                ws_constraints.append([])
                
                ws_constraints.append(["Owner", "Table Name", "Constraint Name", "Source Status",
                                      "Target Status", "Status"])
                header_row = ws_constraints.max_row
                for cell in ws_constraints[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for unique in result['unique_comparison']:
                    ws_constraints.append([
                        unique['owner'],
                        unique['table_name'],
                        unique['constraint_name'],
                        unique['source_status'],
                        unique['target_status'],
                        unique['status']
                    ])
                    
                    row_idx = ws_constraints.max_row
                    
                    if unique['status'] == 'MATCH':
                        ws_constraints[f'F{row_idx}'].fill = pass_fill
                    elif unique['status'] == 'MISSING_IN_TARGET':
                        ws_constraints[f'F{row_idx}'].fill = fail_fill
                    else:
                        ws_constraints[f'F{row_idx}'].fill = warning_fill
                    
                    for cell in ws_constraints[row_idx]:
                        cell.border = border
                
                # Auto-size
                ws_constraints.column_dimensions['A'].width = 15
                ws_constraints.column_dimensions['B'].width = 25
                ws_constraints.column_dimensions['C'].width = 30
                ws_constraints.column_dimensions['D'].width = 15
                ws_constraints.column_dimensions['E'].width = 15
                ws_constraints.column_dimensions['F'].width = 50
                ws_constraints.column_dimensions['G'].width = 20
                
                # Summary
                ws_summary.append(["Detailed Constraints", status,
                                  f"CHECK Missing: {result['check_missing']}, UNIQUE Missing: {result['unique_missing']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
            
            elif result_type == 'partitions':
                # Table Partitions sheet
                ws_parts = wb.create_sheet("Table_Partitions")
                status = result['status']
                
                # Summary
                ws_parts.append(["Table Partitions Validation"])
                ws_parts[1][0].font = Font(bold=True, size=14)
                ws_parts.merge_cells('A1:H1')
                ws_parts.append([])
                ws_parts.append(["Overall Status", status])
                ws_parts.append(["Source Partitions", result['source_count']])
                ws_parts.append(["Target Partitions", result['target_count']])
                ws_parts.append(["Source Partitioned Tables", result['source_tables']])
                ws_parts.append(["Target Partitioned Tables", result['target_tables']])
                ws_parts.append(["Matched", result['match_count']])
                ws_parts.append(["Missing", result['missing_count']])
                ws_parts.append([])
                
                if status == 'PASS':
                    ws_parts['B3'].fill = pass_fill
                else:
                    ws_parts['B3'].fill = fail_fill
                
                # Comparison table
                ws_parts.append(["Partition Comparison"])
                ws_parts[ws_parts.max_row][0].font = Font(bold=True, size=12)
                ws_parts.merge_cells(f'A{ws_parts.max_row}:H{ws_parts.max_row}')
                ws_parts.append([])
                
                ws_parts.append(["Owner", "Table Name", "Partition Name", "Source High Value",
                                "Target High Value", "Source Tablespace", "Target Tablespace", "Status"])
                header_row = ws_parts.max_row
                for cell in ws_parts[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for part in result['partition_comparison']:
                    ws_parts.append([
                        part['table_owner'],
                        part['table_name'],
                        part['partition_name'],
                        part['source_high_value'],
                        part['target_high_value'],
                        part['source_tablespace'],
                        part['target_tablespace'],
                        part['status']
                    ])
                    
                    row_idx = ws_parts.max_row
                    
                    if part['status'] == 'MATCH':
                        ws_parts[f'H{row_idx}'].fill = pass_fill
                    elif part['status'] == 'MISSING_IN_TARGET':
                        ws_parts[f'H{row_idx}'].fill = fail_fill
                    else:
                        ws_parts[f'H{row_idx}'].fill = warning_fill
                    
                    for cell in ws_parts[row_idx]:
                        cell.border = border
                
                for col in range(1, 9):
                    ws_parts.column_dimensions[get_column_letter(col)].width = 20
                
                ws_summary.append(["Table Partitions", status,
                                  f"Source: {result['source_count']}, Target: {result['target_count']}, Missing: {result['missing_count']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
            
            elif result_type == 'scheduler_jobs':
                # Scheduler Jobs sheet
                ws_jobs = wb.create_sheet("Scheduler_Jobs")
                status = result['status']
                
                ws_jobs.append(["Scheduler Jobs Validation"])
                ws_jobs[1][0].font = Font(bold=True, size=14)
                ws_jobs.merge_cells('A1:I1')
                ws_jobs.append([])
                ws_jobs.append(["Overall Status", status])
                ws_jobs.append(["Source Jobs", result['source_count']])
                ws_jobs.append(["Target Jobs", result['target_count']])
                ws_jobs.append(["Matched", result['match_count']])
                ws_jobs.append(["Missing", result['missing_count']])
                ws_jobs.append(["Disabled in Target", result['disabled_count']])
                ws_jobs.append([])
                
                if status == 'PASS':
                    ws_jobs['B3'].fill = pass_fill
                else:
                    ws_jobs['B3'].fill = fail_fill
                
                ws_jobs.append(["Job Comparison"])
                ws_jobs[ws_jobs.max_row][0].font = Font(bold=True, size=12)
                ws_jobs.merge_cells(f'A{ws_jobs.max_row}:I{ws_jobs.max_row}')
                ws_jobs.append([])
                
                ws_jobs.append(["Owner", "Job Name", "Job Type", "Source Enabled",
                               "Target Enabled", "Source State", "Target State", "Schedule Type", "Status"])
                header_row = ws_jobs.max_row
                for cell in ws_jobs[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for job in result['job_comparison']:
                    ws_jobs.append([
                        job['owner'],
                        job['job_name'],
                        job['job_type'],
                        job['source_enabled'],
                        job['target_enabled'],
                        job['source_state'],
                        job['target_state'],
                        job['schedule_type'],
                        job['status']
                    ])
                    
                    row_idx = ws_jobs.max_row
                    
                    if job['status'] == 'MATCH':
                        ws_jobs[f'I{row_idx}'].fill = pass_fill
                    elif job['status'] == 'MISSING_IN_TARGET':
                        ws_jobs[f'I{row_idx}'].fill = fail_fill
                    else:
                        ws_jobs[f'I{row_idx}'].fill = warning_fill
                    
                    for cell in ws_jobs[row_idx]:
                        cell.border = border
                
                for col in range(1, 10):
                    ws_jobs.column_dimensions[get_column_letter(col)].width = 20
                
                ws_summary.append(["Scheduler Jobs", status,
                                  f"Source: {result['source_count']}, Target: {result['target_count']}, Missing: {result['missing_count']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
            
            elif result_type == 'users_roles':
                # Users & Roles sheet
                ws_users = wb.create_sheet("Users_Roles")
                status = result['status']
                
                ws_users.append(["Users & Roles Validation"])
                ws_users[1][0].font = Font(bold=True, size=14)
                ws_users.merge_cells('A1:F1')
                ws_users.append([])
                ws_users.append(["Overall Status", status])
                ws_users.append([])
                
                if status == 'PASS':
                    ws_users['B3'].fill = pass_fill
                else:
                    ws_users['B3'].fill = fail_fill
                
                # Users section
                ws_users.append(["Database Users"])
                ws_users[ws_users.max_row][0].font = Font(bold=True, size=12)
                ws_users.merge_cells(f'A{ws_users.max_row}:F{ws_users.max_row}')
                ws_users.append([])
                
                ws_users.append(["Username", "Source Status", "Target Status",
                                "Source Tablespace", "Target Tablespace", "Status"])
                header_row = ws_users.max_row
                for cell in ws_users[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for user in result['user_comparison']:
                    ws_users.append([
                        user['username'],
                        user['source_status'],
                        user['target_status'],
                        user['source_tablespace'],
                        user['target_tablespace'],
                        user['status']
                    ])
                    
                    row_idx = ws_users.max_row
                    
                    if user['status'] == 'MATCH':
                        ws_users[f'F{row_idx}'].fill = pass_fill
                    elif user['status'] == 'MISSING_IN_TARGET':
                        ws_users[f'F{row_idx}'].fill = fail_fill
                    else:
                        ws_users[f'F{row_idx}'].fill = warning_fill
                    
                    for cell in ws_users[row_idx]:
                        cell.border = border
                
                # Roles section
                ws_users.append([])
                ws_users.append([])
                ws_users.append(["Database Roles"])
                ws_users[ws_users.max_row][0].font = Font(bold=True, size=12)
                ws_users.merge_cells(f'A{ws_users.max_row}:D{ws_users.max_row}')
                ws_users.append([])
                
                ws_users.append(["Role", "Source Password Required", "Target Password Required", "Status"])
                header_row = ws_users.max_row
                for cell in ws_users[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for role in result['role_comparison']:
                    ws_users.append([
                        role['role'],
                        role['source_password_required'],
                        role['target_password_required'],
                        role['status']
                    ])
                    
                    row_idx = ws_users.max_row
                    
                    if role['status'] == 'MATCH':
                        ws_users[f'D{row_idx}'].fill = pass_fill
                    else:
                        ws_users[f'D{row_idx}'].fill = fail_fill
                    
                    for cell in ws_users[row_idx]:
                        cell.border = border
                
                for col in range(1, 7):
                    ws_users.column_dimensions[get_column_letter(col)].width = 25
                
                ws_summary.append(["Users & Roles", status,
                                  f"Users Missing: {result['user_missing']}, Roles Missing: {result['role_missing']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
                summary_row += 1
            
            elif result_type == 'privileges':
                # Privileges & Grants sheet
                ws_privs = wb.create_sheet("Privileges_Grants")
                status = result['status']
                
                ws_privs.append(["Privileges & Grants Validation"])
                ws_privs[1][0].font = Font(bold=True, size=14)
                ws_privs.merge_cells('A1:F1')
                ws_privs.append([])
                ws_privs.append(["Overall Status", status])
                ws_privs.append([])
                
                if status == 'PASS':
                    ws_privs['B3'].fill = pass_fill
                else:
                    ws_privs['B3'].fill = fail_fill
                
                # Object Privileges
                ws_privs.append(["Object Privileges"])
                ws_privs[ws_privs.max_row][0].font = Font(bold=True, size=12)
                ws_privs.merge_cells(f'A{ws_privs.max_row}:F{ws_privs.max_row}')
                ws_privs.append([])
                
                ws_privs.append(["Grantee", "Owner", "Object Name", "Privilege", "Grantable", "Status"])
                header_row = ws_privs.max_row
                for cell in ws_privs[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for priv in result['obj_priv_comparison']:
                    ws_privs.append([
                        priv['grantee'],
                        priv['owner'],
                        priv['object_name'],
                        priv['privilege'],
                        priv['grantable'],
                        priv['status']
                    ])
                    
                    row_idx = ws_privs.max_row
                    
                    if priv['status'] == 'MATCH':
                        ws_privs[f'F{row_idx}'].fill = pass_fill
                    else:
                        ws_privs[f'F{row_idx}'].fill = fail_fill
                    
                    for cell in ws_privs[row_idx]:
                        cell.border = border
                
                # System Privileges
                ws_privs.append([])
                ws_privs.append([])
                ws_privs.append(["System Privileges"])
                ws_privs[ws_privs.max_row][0].font = Font(bold=True, size=12)
                ws_privs.merge_cells(f'A{ws_privs.max_row}:D{ws_privs.max_row}')
                ws_privs.append([])
                
                ws_privs.append(["Grantee", "Privilege", "Admin Option", "Status"])
                header_row = ws_privs.max_row
                for cell in ws_privs[header_row]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                for priv in result['sys_priv_comparison']:
                    ws_privs.append([
                        priv['grantee'],
                        priv['privilege'],
                        priv['admin_option'],
                        priv['status']
                    ])
                    
                    row_idx = ws_privs.max_row
                    
                    if priv['status'] == 'MATCH':
                        ws_privs[f'D{row_idx}'].fill = pass_fill
                    else:
                        ws_privs[f'D{row_idx}'].fill = fail_fill
                    
                    for cell in ws_privs[row_idx]:
                        cell.border = border
                
                for col in range(1, 7):
                    ws_privs.column_dimensions[get_column_letter(col)].width = 25
                
                ws_summary.append(["Privileges & Grants", status,
                                  f"Object Privs Missing: {result['obj_missing']}, System Privs Missing: {result['sys_missing']}"])
                if status == 'PASS':
                    ws_summary[f'B{summary_row}'].fill = pass_fill
                else:
                    ws_summary[f'B{summary_row}'].fill = fail_fill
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
            self.validate_triggers_detailed()
            self.validate_database_size()
            self.validate_active_connections()
            # New validations
            self.validate_db_links()
            self.validate_synonyms()
            self.validate_views()
            self.validate_constraints_detailed()
            self.validate_partitions()
            self.validate_scheduler_jobs()
            self.validate_users_roles()
            self.validate_privileges()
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
            
            if ask_confirmation("Validate triggers in detail (show missing triggers)?"):
                self.validate_triggers_detailed()
            
            if ask_confirmation("Validate database size and tablespaces?"):
                self.validate_database_size()
            
            if ask_confirmation("Capture active connections?"):
                self.validate_active_connections()
            
            # New validations
            if ask_confirmation("Validate DB Links?"):
                self.validate_db_links()
            
            if ask_confirmation("Validate Synonyms (Public & Private)?"):
                self.validate_synonyms()
            
            if ask_confirmation("Validate Views (Regular & Materialized)?"):
                self.validate_views()
            
            if ask_confirmation("Validate Detailed Constraints (CHECK, UNIQUE)?"):
                self.validate_constraints_detailed()
            
            if ask_confirmation("Validate Table Partitions?"):
                self.validate_partitions()
            
            if ask_confirmation("Validate Scheduler Jobs?"):
                self.validate_scheduler_jobs()
            
            if ask_confirmation("Validate Users & Roles?"):
                self.validate_users_roles()
            
            if ask_confirmation("Validate Privileges & Grants?"):
                self.validate_privileges()
        
        # Generate report
        if self.results:
            self.generate_excel_report(output_file)
        else:
            print_warning("No validations run, no report generated")
        
        # Cleanup connections
        self._cleanup()
        
        return True


def main():
    parser = argparse.ArgumentParser(description='Enhanced Oracle DB Migration Validator')
    parser.add_argument('--config', '-c', required=True, help='Config YAML file')
    parser.add_argument('--output', '-o', 
                       default=f'comparison_report.xlsx',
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
