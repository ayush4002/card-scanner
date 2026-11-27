"""
Convenience launcher script for Card Scanner.
Usage: python run.py
"""
import sys
import os

# Ensure card_scanner package is in python path
current_dir = os.path.dirname(os.path.abspath(__file__))
if current_dir not in sys.path:
    sys.path.insert(0, current_dir)

from card_scanner.main import main

if __name__ == "__main__":
    main()
