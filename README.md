# DB Sync Validator

[![Python Version](https://img.shields.io/badge/python-3.7%2B-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Maintenance](https://img.shields.io/badge/Maintained%3F-yes-green.svg)](https://github.com/yourusername/db-sync-validator/graphs/commit-activity)
[![GitHub issues](https://img.shields.io/github/issues/yourusername/db-sync-validator)](https://github.com/yourusername/db-sync-validator/issues)

**Comprehensive database comparison tool for Oracle migration validation**

A powerful Python utility that performs deep comparison between two Oracle database instances. Essential for database migrations where you need to ensure the target database is perfectly synchronized with the source, identifying any discrepancies with precision.

---

## 🎯 Why Use This Tool?

When migrating databases (especially with AWS DMS or similar tools), you need confidence that:
- ✅ All tables have identical row counts
- ✅ All constraints (PKs, FKs) are properly migrated
- ✅ Indexes are correctly created
- ✅ Sequences are synchronized
- ✅ Stored procedures, functions, and triggers are present
- ✅ No data loss or corruption occurred

**DB Sync Validator** automates this entire validation process and generates beautiful Excel reports showing exactly what matches and what doesn't.

## ✨ Features

- 🔍 **Deep Database Comparison** - Compares 10+ database aspects automatically
- 📊 **Excel & HTML Reports** - Professional reports with color-coded pass/fail status
- 🎯 **Actual Row Counts** - Runs real `COUNT(*)` queries on every table
- 🔐 **Constraint Validation** - Verifies all primary keys, foreign keys, and indexes
- 📈 **Sequence Tracking** - Compares sequence current values
- 🗄️ **Object Inventory** - Counts procedures, functions, triggers, packages
- 👥 **Active Connections** - Lists current database connections
- 🎨 **Beautiful Terminal Output** - Color-coded progress with real-time feedback
- ⚙️ **Two Modes** - Interactive (step-by-step) or automated (CI/CD friendly)
- 🚀 **Zero Oracle Client Needed** - Uses pure Python `oracledb` in thin mode

## 📋 Table of Contents

- [Prerequisites](#prerequisites)
- [Installation](#installation)
- [Quick Start](#quick-start)
- [Configuration](#configuration)
- [Usage](#usage)
  - [Interactive Mode](#interactive-mode-recommended)
  - [Automated Mode](#automated-mode)
- [Validation Checks](#validation-checks)
- [Reading the Reports](#reading-the-reports)
- [Best Practices](#best-practices)
- [Troubleshooting](#troubleshooting)
- [Contributing](#contributing)
- [License](#license)

## 🔧 Prerequisites

### Python 3.7+

```bash
python3 --version
```

### Required Python Packages

All dependencies are listed in `requirements.txt` and will be installed automatically.

## 📦 Installation

### Option 1: Clone and Install (Recommended)

```bash
# Clone the repository
git clone https://github.com/yourusername/db-sync-validator.git
cd db-sync-validator

# Install dependencies
pip install -r requirements.txt

# Or install in development mode
pip install -e .
```

### Option 2: Direct Installation (Future)

```bash
# Once published to PyPI
pip install db-sync-validator
```

## 🚀 Quick Start

### 1. Create Configuration File

```bash
cp config.yaml.example config.yaml
```

### 2. Edit Configuration

Edit `config.yaml` with your database credentials:

```yaml
source_database:
  host: source-db.region.rds.amazonaws.com
  port: 1521
  service_name: ORCL
  username: your_username
  password: your_password

target_database:
  host: target-db.region.rds.amazonaws.com
  port: 1521
  service_name: ORCL
  username: your_username
  password: your_password

schemas:
  - YOUR_SCHEMA
```

### 3. Run Validation

```bash
# Interactive mode (recommended for first-time users)
python3 enhanced_validator.py --config config.yaml

# Automated mode (for CI/CD)
python3 db_migration_validator.py --config config.yaml
```

### 4. Review the Report

Open the generated `enhanced_report.xlsx` file to see detailed comparison results!

## ⚙️ Configuration

### Basic Configuration

The `config.yaml` file requires:

- **source_database**: Connection details for the source (original) database
- **target_database**: Connection details for the target (migrated) database  
- **schemas**: List of schemas to validate

### Secure Your Configuration

```bash
# Restrict file permissions
chmod 600 config.yaml

# Ensure it's in .gitignore (already included)
cat .gitignore | grep config.yaml
```

> **⚠️ Security Warning**: Never commit `config.yaml` to version control. The `.gitignore` file is pre-configured to exclude it.

## 📖 Usage

### Interactive Mode (Recommended)

The interactive validator gives you control over each validation step:

```bash
python3 enhanced_validator.py --config config.yaml
```

**Features:**
- ✅ Tests connections before starting
- 📋 Shows all validation checks
- ❓ Asks for confirmation before each validation group
- 📊 Generates comprehensive Excel report
- 🎨 Real-time color-coded terminal output

**Perfect for:** Initial validations, exploring what's different, learning the tool

### Automated Mode

Run all validations without prompts:

```bash
python3 db_migration_validator.py --config config.yaml
```

**Features:**
- 🤖 Fully automated execution
- 📊 Generates HTML report
- 🔄 Perfect for scheduled jobs
- 🚀 CI/CD integration ready

**Perfect for:** Continuous monitoring, scheduled validation, CI/CD pipelines

### Command-Line Options

```bash
# Specify custom output file
python3 enhanced_validator.py --config config.yaml --output my_report.xlsx

# Run in auto mode (no prompts)
python3 enhanced_validator.py --config config.yaml --auto

# View help
python3 enhanced_validator.py --help
```

## 🔍 Validation Checks

DB Sync Validator performs comprehensive validation across multiple dimensions:

| Check Category | What It Validates | Comparison Method |
|---------------|-------------------|-------------------|
| **Table Row Counts** | Runs `COUNT(*)` on every table | Exact count match |
| **Primary Keys** | All PK constraints exist and match | Constraint-by-constraint |
| **Foreign Keys** | All FK constraints and references | Constraint-by-constraint |
| **Indexes** | All indexes, types, and uniqueness | Index-by-index |
| **Sequences** | Sequence definitions and current values | Value comparison |
| **Database Objects** | Procedures, functions, triggers, packages | Count and validity |
| **Active Connections** | Current database sessions | Connection listing |

### Detailed Validation Process

1. **Connection Testing** - Verifies connectivity to both databases
2. **Schema Discovery** - Identifies all tables in specified schemas
3. **Row Count Validation** - Executes `SELECT COUNT(*) FROM <table>` on each table
4. **Constraint Analysis** - Compares all constraints from `dba_constraints`
5. **Index Comparison** - Validates all indexes from `dba_indexes`
6. **Sequence Sync** - Checks sequence values from `dba_sequences`
7. **Object Inventory** - Counts all database objects from `dba_objects`
8. **Connection Audit** - Lists active sessions from `v$session`

## 📊 Reading the Reports

### Excel Report Structure

The generated Excel file contains multiple sheets:

#### 1. **Summary** Sheet
- Overall validation status
- Quick pass/fail overview
- Color-coded results:
  - 🟢 Green = Passed
  - 🔴 Red = Failed  
  - 🟡 Yellow = Warning

#### 2. **Table Row Counts** Sheet
- Every table with source and target counts
- Difference calculation
- Status for each table

#### 3. **Constraints** Sheets
- Primary Keys comparison
- Foreign Keys comparison
- Missing/Extra constraints highlighted

#### 4. **Sequences** Sheet
- Current values for each sequence
- Difference tracking
- Behind/Ahead status

#### 5. **Database Objects** Sheet
- Object type counts
- Valid vs Invalid objects
- Status comparison

#### 6. **Active Connections** Sheet
- Current database sessions
- User and application information

### Status Meanings

- ✅ **PASS** / **MATCH** - Source and target are identical
- ❌ **FAIL** / **MISMATCH** - Differences detected, requires attention
- ⚠️ **WARNING** - Minor differences or acceptable variance
- ℹ️ **INFO** - Informational, not a validation failure

## 📅 Best Practices

### Migration Validation Schedule

#### Pre-Migration Baseline
```bash
python3 enhanced_validator.py --config config.yaml --output baseline_report.xlsx
```
Establish a baseline before any migration work begins.

#### Post-Full-Load Validation
```bash
python3 enhanced_validator.py --config config.yaml --output fullload_report.xlsx
```
After DMS full load completes, validate all data is present.

#### Pre-Cutover Validation
```bash
python3 enhanced_validator.py --config config.yaml --output precutover_report.xlsx
```
Final validation before switching applications to the new database.

#### Post-Cutover Verification
```bash
python3 enhanced_validator.py --config config.yaml --output postcutover_report.xlsx
```
Confirm migration success after cutover.

### Continuous Monitoring

Set up a cron job for periodic validation during replication:

```bash
# Run validation every 6 hours
0 */6 * * * cd /path/to/db-sync-validator && python3 enhanced_validator.py --config config.yaml --auto --output reports/$(date +\%Y\%m\%d_\%H\%M).xlsx
```

## 🐛 Troubleshooting

### Connection Issues

**Problem**: `oracledb.DatabaseError: DPY-6001: cannot connect`

**Solutions**:
1. Verify network connectivity: `ping your-db-host.rds.amazonaws.com`
2. Check security groups allow traffic from your IP
3. Verify credentials in `config.yaml`
4. Test with `sqlplus` if available

### Permission Errors

**Problem**: `ORA-00942: table or view does not exist`

**Solution**: Grant necessary privileges to your user:
```sql
GRANT SELECT ANY DICTIONARY TO your_schema;
-- OR specific grants:
GRANT SELECT ON dba_tables TO your_schema;
GRANT SELECT ON dba_constraints TO your_schema;
GRANT SELECT ON dba_indexes TO your_schema;
GRANT SELECT ON dba_sequences TO your_schema;
GRANT SELECT ON dba_objects TO your_schema;
GRANT SELECT ON v$session TO your_schema;
```

### No Tables Found

**Problem**: Script reports "No tables found"

**Solutions**:
1. Verify schema name is UPPERCASE in `config.yaml`
2. Check that the schema actually exists
3. Ensure user has SELECT privileges
4. Try running manually: `SELECT * FROM all_tables WHERE owner = 'YOUR_SCHEMA'`

### High Number of Failures

**Problem**: Many tables show FAIL status

**Possible Causes**:
1. **DMS not complete** - Check AWS DMS console for task status
2. **CDC lag** - Wait for change data capture to catch up
3. **Schema objects missing** - DMS doesn't migrate all objects automatically
4. **Constraints disabled** - Some migrations disable constraints during load

## 🤝 Contributing

Contributions are welcome! Here's how you can help:

### Reporting Issues

1. Check existing [issues](https://github.com/yourusername/db-sync-validator/issues)
2. Create a new issue with:
   - Clear description of the problem
   - Steps to reproduce
   - Expected vs actual behavior
   - Environment details (OS, Python version, database version)

### Submitting Changes

1. Fork the repository
2. Create a feature branch: `git checkout -b feature/amazing-feature`
3. Make your changes
4. Test thoroughly
5. Commit: `git commit -m 'Add amazing feature'`
6. Push: `git push origin feature/amazing-feature`
7. Open a Pull Request

### Development Setup

```bash
# Clone your fork
git clone https://github.com/yourusername/db-sync-validator.git
cd db-sync-validator

# Install with dev dependencies
pip install -e ".[dev]"

# Run tests (when available)
pytest
```

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

- Built for database migration professionals
- Tested with AWS DMS Oracle migrations
- Inspired by the need for reliable migration validation

## 📞 Support

- 📖 [Documentation](https://github.com/yourusername/db-sync-validator#readme)
- 🐛 [Issue Tracker](https://github.com/yourusername/db-sync-validator/issues)
- 💬 [Discussions](https://github.com/yourusername/db-sync-validator/discussions)

---

**Made with ❤️ for database professionals**

**Happy Migrating! 🚀**
