"""
Entry point for Card Scanner.
"""
import sys
from card_scanner.ui.app import CardScannerApp

def main():
    app = CardScannerApp()
    app.mainloop()

if __name__ == "__main__":
    main()
