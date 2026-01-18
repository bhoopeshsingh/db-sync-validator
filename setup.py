#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
DB Sync Validator - Setup Configuration
A comprehensive database comparison tool for migration validation
"""

from setuptools import setup, find_packages
from pathlib import Path

# Read the README for long description
this_directory = Path(__file__).parent
long_description = (this_directory / "README.md").read_text(encoding='utf-8')

setup(
    name='db-sync-validator',
    version='1.0.0',
    description='Comprehensive database comparison tool for Oracle migration validation',
    long_description=long_description,
    long_description_content_type='text/markdown',
    author='DB Sync Validator Contributors',
    url='https://github.com/yourusername/db-sync-validator',
    license='MIT',
    
    # Package discovery
    packages=find_packages(exclude=['tests', 'docs']),
    py_modules=[
        'enhanced_validator',
        'interactive_validator',
        'db_migration_validator'
    ],
    
    # Dependencies
    install_requires=[
        'oracledb>=1.0.0',
        'PyYAML>=6.0',
        'openpyxl>=3.0.0',
    ],
    
    # Optional dependencies
    extras_require={
        'dev': [
            'pytest>=7.0.0',
            'pytest-cov>=4.0.0',
            'black>=22.0.0',
            'flake8>=5.0.0',
        ],
    },
    
    # Python version requirement
    python_requires='>=3.7',
    
    # Entry points for command-line scripts
    entry_points={
        'console_scripts': [
            'db-sync-validator=enhanced_validator:main',
            'db-sync-interactive=interactive_validator:main',
            'db-migration-validator=db_migration_validator:main',
        ],
    },
    
    # Classifiers for PyPI
    classifiers=[
        'Development Status :: 5 - Production/Stable',
        'Intended Audience :: Developers',
        'Intended Audience :: System Administrators',
        'License :: OSI Approved :: MIT License',
        'Programming Language :: Python :: 3',
        'Programming Language :: Python :: 3.7',
        'Programming Language :: Python :: 3.8',
        'Programming Language :: Python :: 3.9',
        'Programming Language :: Python :: 3.10',
        'Programming Language :: Python :: 3.11',
        'Topic :: Database',
        'Topic :: Software Development :: Quality Assurance',
        'Topic :: System :: Systems Administration',
        'Operating System :: OS Independent',
    ],
    
    # Keywords for discovery
    keywords='database migration validation oracle aws dms comparison sync',
    
    # Project URLs
    project_urls={
        'Bug Reports': 'https://github.com/yourusername/db-sync-validator/issues',
        'Source': 'https://github.com/yourusername/db-sync-validator',
        'Documentation': 'https://github.com/yourusername/db-sync-validator#readme',
    },
    
    # Include additional files
    include_package_data=True,
    package_data={
        '': ['README.md', 'LICENSE', 'CHANGELOG.md', 'config.yaml.example'],
    },
)
