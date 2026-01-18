#!/bin/bash
# Quick Start Script for Oracle Database Migration Validator
# This script helps you get started quickly

set -e

echo "=============================================="
echo "Oracle DB Migration Validator - Quick Start"
echo "=============================================="
echo

# Check Python version
echo "Step 1: Checking Python version..."
if command -v python3 &> /dev/null; then
    PYTHON_VERSION=$(python3 --version)
    echo "✓ Found: $PYTHON_VERSION"
else
    echo "✗ Python 3 not found. Please install Python 3.7+"
    exit 1
fi
echo

# Check if pip is available
echo "Step 2: Checking pip..."
if command -v pip3 &> /dev/null; then
    echo "✓ pip3 is available"
else
    echo "✗ pip3 not found. Please install pip3"
    exit 1
fi
echo

# Install dependencies
echo "Step 3: Installing Python dependencies..."
echo "Running: pip3 install -r requirements.txt"
pip3 install -r requirements.txt
echo "✓ Dependencies installed"
echo

# Check Python oracledb library
echo "Step 4: Checking python-oracledb library..."
if python3 -c "import oracledb; print('✓ python-oracledb is installed correctly')" 2>/dev/null; then
    python3 -c "import oracledb; print('  Version:', oracledb.__version__)"
    echo "  Mode: Thin (no Oracle Instant Client required)"
else
    echo "✗ python-oracledb not installed"
    echo "  Run: pip3 install oracledb"
    exit 1
fi
echo

# Create config file if it doesn't exist
echo "Step 5: Setting up configuration..."
if [ ! -f "config.yaml" ]; then
    echo "Creating config.yaml from template..."
    cp config.yaml.example config.yaml
    chmod 600 config.yaml
    echo "✓ Created config.yaml (permissions set to 600)"
    echo
    echo "⚠️  IMPORTANT: Edit config.yaml with your database credentials before running!"
    echo
else
    echo "✓ config.yaml already exists"
    echo
fi

# Create reports directory
echo "Step 6: Creating reports directory..."
mkdir -p reports
echo "✓ Created reports/ directory"
echo

echo "=============================================="
echo "Setup Complete!"
echo "=============================================="
echo
echo "Next Steps:"
echo "  1. Edit config.yaml with your database credentials"
echo "  2. Run the validator:"
echo "     python3 db_migration_validator.py --config config.yaml"
echo
echo "The HTML report will be generated automatically."
echo
echo "For help:"
echo "  python3 db_migration_validator.py --help"
echo
