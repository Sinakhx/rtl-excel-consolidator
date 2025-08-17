# Excel Sheets Consolidator

A user-friendly desktop application for consolidating multiple Excel sheets into a single file with proper formatting and RTL (Right-to-Left) support for Persian/Arabic text.

<img src="./assets/picture.png" alt="Excel Consolidator Screenshot" style="border-radius: 10px; box-shadow: 0 0 10px rgba(0, 0, 0, 0.2);">

## 🌟 Features

-   **Drag & Drop Interface**: Simply drag your Excel file into the application
-   **Multi-sheet Processing**: Consolidates all sheets from a single Excel file
-   **RTL Support**: Proper formatting for Persian/Arabic text with right-to-left alignment
-   **Smart Data Formatting**:
    -   Automatic time formatting (HH:MM)
    -   Employee ID formatting (removes unnecessary decimals)
    -   Handles various Excel data types
-   **Progress Tracking**: Real-time processing status and detailed logs
-   **Bilingual UI**: English and Persian interface elements
-   **Auto-sizing Columns**: Automatically adjusts column widths for optimal display

## 📋 Requirements

-   Python 3.7+
-   Windows/macOS/Linux
-   Excel files (.xlsx, .xls)

## 🚀 Installation

### Option 1: Run from Source

1. Clone the repository:

```bash
git clone https://github.com/yourusername/excel-consolidator.git
cd excel-consolidator
```

2. Install dependencies:

```bash
pip install -r requirements.txt
```

3. Run the application:

```bash
python excel_consolidator.py
```

### Option 2: Build Executable

1. Install dependencies:

```bash
pip install -r requirements.txt
```

2. Run the build script:

```bash
python build.py
```

3. Find the executable in the `dist` folder

## 📖 Usage

1. **Launch the Application**

    - Run `python excel_consolidator.py` or double-click the executable

2. **Select Excel File**

    - Drag and drop your Excel file into the designated area, OR
    - Click "Browse File" to select manually

3. **Process the File**

    - Click "Process & Consolidate" button
    - Monitor progress in the results area

4. **Output**
    - Consolidated file will be saved in the same directory as the input file
    - Filename format: `original_name_consolidated_YYYY-MM-DD_HH-MM-SS.xlsx`

## 📊 Data Structure

The application expects Excel sheets with the following column structure:

| Column | Persian Header | English Equivalent |
| ------ | -------------- | ------------------ |
| A      | شماره پرسنلی   | Employee ID        |
| B      | نام            | First Name         |
| C      | نام خانوادگی   | Last Name          |
| D      | تاریخ          | Date               |
| E      | ساعت           | Time               |
| F      | روز بعد        | Next Day           |

## ⚙️ Configuration

### Standard Headers

The application uses fixed headers in Persian:

```python
['شماره پرسنلی', 'نام', 'نام خانوادگی', 'تاریخ', 'ساعت', 'روز بعد']
```

### Time Formatting

-   Supports various time formats: HH:MM:SS, HH:MM, Excel decimal time
-   Outputs standardized HH:MM format

### Employee ID Formatting

-   Removes unnecessary decimal places (e.g., 12345.0 → 12345)
-   Preserves actual decimal values

## 🔧 Technical Details

### Dependencies

-   `tkinter` - GUI framework
-   `pandas` - Data manipulation
-   `openpyxl` - Excel file handling
-   `tkinterdnd2` - Drag and drop functionality

### File Processing

-   Uses `openpyxl` for raw cell access to preserve data integrity
-   Processes sheets sequentially with error handling
-   Skips empty sheets automatically
-   Maintains data types and formatting

### Output Formatting

-   RTL worksheet orientation
-   Auto-adjusted column widths
-   Right-aligned text for Persian content
-   Timestamp-based unique filenames

## 🐛 Troubleshooting

### Common Issues

**Application won't start:**

-   Ensure all dependencies are installed: `pip install -r requirements.txt`
-   Check Python version (3.7+ required)

**File not processing:**

-   Verify file is a valid Excel format (.xlsx, .xls)
-   Check that sheets contain data (not just headers)
-   Ensure file is not corrupted or password-protected

**Missing data in output:**

-   Application skips rows where first 3 columns are empty
-   Check source data formatting

**Build fails:**

-   Update PyInstaller: `pip install --upgrade pyinstaller`
-   Try building with `--debug` flag for detailed error messages

## 🤝 Contributing

Contributions are welcome! Please feel free to submit a Pull Request. For major changes, please open an issue first to discuss what you would like to change.

### Development Setup

1. Fork the repository
2. Create a feature branch: `git checkout -b feature-name`
3. Make your changes
4. Test thoroughly
5. Commit your changes: `git commit -am 'Add some feature'`
6. Push to the branch: `git push origin feature-name`
7. Submit a pull request

## 📝 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

This project was developed with the generous support and sponsorship of **[Saman Insurance (Si24)](https://si24.ir)**.

Special thanks to Saman Insurance for supporting open-source development and enabling tools that benefit the community.

## 📧 Support

If you encounter any issues or have questions, please:

1. Check the troubleshooting section above
2. Search existing issues on GitHub
3. Create a new issue with detailed description and error messages

---

**Made with ❤️ for Excel data consolidation**
