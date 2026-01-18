# Changelog

All notable changes to DB Sync Validator will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.0.0] - 2026-01-18

### Added
- Initial release of DB Sync Validator
- Oracle database connection and validation support
- Comprehensive table row count comparison with actual COUNT(*) queries
- Primary key and foreign key constraint validation
- Index inventory comparison
- Sequence value comparison and validation
- Database objects validation (procedures, functions, triggers, packages)
- Active database connections monitoring
- Interactive validation mode with Y/N prompts for each validation group
- Automated validation mode for continuous integration
- Excel report generation with multiple sheets:
  - Summary dashboard with color-coded status
  - Detailed table row counts with differences
  - Constraint validation details
  - Index comparison
  - Sequence value tracking
  - Database objects inventory
  - Active connections list
- HTML report generation (legacy support)
- Color-coded terminal output for better readability
- YAML-based configuration for database credentials
- Support for multiple schema validation
- Smart connection handling with both DBA and ALL views fallback
- Comprehensive error handling and user-friendly messages

### Features
- ✅ Automated validation with 10+ comprehensive checks
- 📊 Visual Excel and HTML reports with pass/fail status
- 🔍 Deep comparison of schema objects across source and target
- 🎯 Smart comparison with intelligent matching
- 🚀 Easy YAML-based configuration
- 🎨 Beautiful terminal output with colors and progress indicators
- 🔐 Secure credential handling with .gitignore protection

### Documentation
- Comprehensive README with installation and usage instructions
- Troubleshooting guide for common issues
- Security best practices
- Advanced usage examples
- Configuration templates

## [Unreleased]

### Planned
- PostgreSQL database support
- MySQL/MariaDB support
- Data sampling and comparison
- Automated test suite
- CI/CD integration examples
- Docker containerization
- Web-based dashboard
