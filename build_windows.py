import os
import sys
import shutil
from PyInstaller.__main__ import run

def build_windows():
    # Clean previous builds
    if os.path.exists('build'):
        shutil.rmtree('build')
    if os.path.exists('dist'):
        shutil.rmtree('dist')
    
    # Determine the separator based on the OS
    separator = ';' if sys.platform == 'win32' else ':'
    
    # Create spec file arguments
    args = [
        'caisse_gui.py',  # Main script
        '--name=CafeZaid',  # Name of the executable
        '--onefile',  # Create a single executable
        '--windowed',  # Don't show console window
        f'--add-data=images{separator}images',  # Include images directory
        f'--add-data=categories.json{separator}.',  # Include categories file
        f'--add-data=users.json{separator}.',  # Include users file
        f'--add-data=settings.json{separator}.',  # Include settings file
        '--hidden-import=PIL._tkinter_finder',  # Required for PIL
        '--hidden-import=openpyxl',  # Required for Excel support
        '--hidden-import=tkcalendar',  # Required for calendar widget
        '--hidden-import=telegram',  # Required for Telegram bot
        '--hidden-import=telegram.ext',  # Required for Telegram bot
        '--hidden-import=telegram.error',  # Required for Telegram bot
        '--hidden-import=telegram.constants',  # Required for Telegram bot
        '--hidden-import=telegram.utils',  # Required for Telegram bot
        '--hidden-import=telegram.utils.helpers',  # Required for Telegram bot
        '--hidden-import=telegram.utils.request',  # Required for Telegram bot
        '--hidden-import=telegram.utils.types',  # Required for Telegram bot
        '--clean',  # Clean PyInstaller cache
        '--noconfirm',  # Don't confirm overwrite
    ]
    
    # Add icon only if it exists
    if os.path.exists('images/icon.ico'):
        args.append('--icon=images/icon.ico')
    
    # Run PyInstaller
    run(args)
    
    # Create distribution directory
    dist_dir = 'dist/CafeZaid'
    if os.path.exists(dist_dir):
        if os.path.isfile(dist_dir):
            os.remove(dist_dir)
        else:
            shutil.rmtree(dist_dir)
    os.makedirs(dist_dir)
    
    # Create necessary subdirectories
    os.makedirs(os.path.join(dist_dir, 'images'), exist_ok=True)
    
    # Copy necessary files to dist directory
    files_to_copy = [
        'categories.json',
        'users.json',
        'settings.json',
        'README.md'
    ]
    
    for file in files_to_copy:
        if os.path.exists(file):
            shutil.copy2(file, dist_dir)
    
    # Copy images directory separately
    if os.path.exists('images'):
        for item in os.listdir('images'):
            s = os.path.join('images', item)
            d = os.path.join(dist_dir, 'images', item)
            if os.path.isfile(s):
                shutil.copy2(s, d)
            elif os.path.isdir(s):
                shutil.copytree(s, d)
    
    print("Build completed successfully!")
    print(f"Executable location: {os.path.abspath('dist/CafeZaid.exe')}")
    print(f"Distribution folder: {os.path.abspath(dist_dir)}")

if __name__ == '__main__':
    build_windows() 