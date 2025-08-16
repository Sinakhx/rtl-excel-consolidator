import subprocess
import sys
import os
import shutil

def run_command(command, description):
    """Run a command and handle errors"""
    print(f"\n{'='*50}")
    print(f"{description}")
    print(f"{'='*50}")
    
    try:
        result = subprocess.run(command, shell=True, check=True, 
                              capture_output=False, text=True)
        print(f"✓ {description} completed successfully")
        return True
    except subprocess.CalledProcessError as e:
        print(f"✗ {description} failed with error code {e.returncode}")
        return False

def main():
    print("Excel Consolidator - Build Script")
    print("=" * 50)
    
    # Check if main script exists
    if not os.path.exists("excel_consolidator.py"):
        print("✗ ERROR: excel_consolidator.py not found!")
        print("Make sure you're running this in the correct directory.")
        input("Press Enter to exit...")
        return
    
    # Clean previous build
    if os.path.exists("dist"):
        print("🧹 Cleaning previous build...")
        shutil.rmtree("dist")
    if os.path.exists("build"):
        shutil.rmtree("build")
    if os.path.exists("ExcelConsolidator.spec"):
        os.remove("ExcelConsolidator.spec")
    
    # Step 1: Upgrade pip
    if not run_command("python -m pip install --upgrade pip", "Upgrading pip"):
        print("⚠️ Pip upgrade failed, but continuing...")
    
    # Step 2: Install requirements
    packages = ["pandas", "openpyxl", "tkinterdnd2", "pyinstaller"]
    for package in packages:
        if not run_command(f"pip install {package}", f"Installing {package}"):
            print(f"✗ Failed to install {package}")
            input("Press Enter to exit...")
            return
    
    # Step 3: Build executable
    build_command = [
        "pyinstaller",
        "--onefile",
        "--windowed", 
        "--name=ExcelConsolidator",
        "--clean",
        "--distpath=dist",
        "excel_consolidator.py"
    ]
    
    if not run_command(" ".join(build_command), "Building executable"):
        print("✗ Build failed!")
        input("Press Enter to exit...")
        return
    
    # Step 4: Check result
    exe_path = os.path.join("dist", "ExcelConsolidator.exe")
    if os.path.exists(exe_path):
        file_size = os.path.getsize(exe_path) / (1024 * 1024)  # MB
        print(f"\n🎉 SUCCESS!")
        print(f"✓ ExcelConsolidator.exe created successfully")
        print(f"📁 Location: {os.path.abspath(exe_path)}")
        print(f"📊 Size: {file_size:.1f} MB")
        
        # Open dist folder
        try:
            if sys.platform == "win32":
                os.startfile("dist")
            else:
                subprocess.run(["open", "dist"])  # macOS
        except:
            pass
    else:
        print(f"\n✗ Build failed - ExcelConsolidator.exe not found")
    
    input("\nPress Enter to exit...")

if __name__ == "__main__":
    main()