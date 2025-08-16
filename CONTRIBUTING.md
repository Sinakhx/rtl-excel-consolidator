# Contributing to Excel Sheets Consolidator

Thank you for your interest in contributing to Excel Sheets Consolidator! We welcome contributions from developers of all skill levels.

## 🚀 Getting Started

### Prerequisites

-   Python 3.7 or higher
-   Git
-   Basic knowledge of Python and Tkinter

### Setting up the Development Environment

1. **Fork the repository**

    ```bash
    # Click the "Fork" button on GitHub, then clone your fork
    git clone https://github.com/your-username/excel-sheets-consolidator.git
    cd excel-sheets-consolidator
    ```

2. **Create a virtual environment**

    ```bash
    python -m venv venv
    # On Windows
    venv\Scripts\activate
    # On macOS/Linux
    source venv/bin/activate
    ```

3. **Install dependencies**

    ```bash
    pip install -r requirements.txt
    ```

4. **Test the application**
    ```bash
    python excel_consolidator.py
    ```

## 🔄 Development Workflow

1. **Create a feature branch**

    ```bash
    git checkout -b feature/your-feature-name
    # or for bug fixes
    git checkout -b fix/issue-description
    ```

2. **Make your changes**

    - Follow the existing code style
    - Add comments for complex logic
    - Update documentation if needed

3. **Test your changes**

    - Test the application manually with sample Excel files
    - Ensure the GUI works properly
    - Test edge cases and error handling

4. **Commit your changes**

    ```bash
    git add .
    git commit -m "feat: add new feature description"
    # or
    git commit -m "fix: resolve issue with data formatting"
    ```

5. **Push and create a Pull Request**
    ```bash
    git push origin feature/your-feature-name
    ```

## 📝 Commit Message Guidelines

Use conventional commit format:

-   `feat:` - New features
-   `fix:` - Bug fixes
-   `docs:` - Documentation updates
-   `style:` - Code style changes (formatting, etc.)
-   `refactor:` - Code refactoring
-   `test:` - Adding or updating tests
-   `build:` - Build system changes

**Examples:**

```
feat: add support for CSV export
fix: handle empty cells in time column
docs: update installation instructions
style: format code with black formatter
```

## 🐛 Reporting Issues

When reporting issues, please include:

1. **Clear description** of the problem
2. **Steps to reproduce** the issue
3. **Expected behavior** vs actual behavior
4. **System information** (OS, Python version)
5. **Sample files** (if applicable and not sensitive)
6. **Screenshots** of error messages or UI issues

### Issue Template

```markdown
## Bug Description

Brief description of the issue

## Steps to Reproduce

1. Step one
2. Step two
3. Step three

## Expected Behavior

What should happen

## Actual Behavior

What actually happens

## System Info

-   OS: Windows 10 / macOS 12 / Ubuntu 20.04
-   Python Version: 3.9.0
-   App Version: 1.0.0

## Additional Context

Any other relevant information
```

## 💡 Suggesting Features

We welcome feature suggestions! Please:

1. **Check existing issues** to avoid duplicates
2. **Describe the feature** clearly
3. **Explain the use case** and benefits
4. **Consider implementation complexity**

## 🧪 Testing Guidelines

### Manual Testing

-   Test with various Excel file formats (.xlsx, .xls)
-   Test with files containing different data types
-   Test with empty sheets and malformed data
-   Test drag-and-drop functionality
-   Test on different operating systems if possible

### Test Cases to Consider

-   Files with mixed data types
-   Large files (1000+ rows)
-   Files with special characters
-   Files with merged cells
-   Password-protected files
-   Corrupted files

## 📋 Code Style Guidelines

### Python Code Style

-   Follow [PEP 8](https://pep8.org/) style guide
-   Use meaningful variable names
-   Add docstrings to functions and classes
-   Keep functions focused and small
-   Handle exceptions gracefully

### GUI Guidelines

-   Maintain bilingual support (English/Persian)
-   Follow existing UI patterns
-   Ensure accessibility
-   Test on different screen resolutions
-   Maintain RTL text support

### Example Code Style

```python
def format_time_value(self, cell_value):
    """
    Format time values to HH:mm format.

    Args:
        cell_value: Raw cell value from Excel

    Returns:
        str: Formatted time string in HH:MM format
    """
    if cell_value is None:
        return ""

    try:
        # Implementation here
        pass
    except Exception as e:
        self.log_message(f"Error formatting time: {e}")
        return str(cell_value) if cell_value else ""
```

## 🏗️ Architecture Overview

### Key Components

-   **ExcelConsolidatorApp**: Main application class
-   **GUI Components**: Tkinter-based user interface
-   **File Processing**: openpyxl and pandas integration
-   **Data Formatting**: Time and ID formatting functions

### File Structure

```
excel-sheets-consolidator/
├── excel_consolidator.py    # Main application
├── build.py                 # Build script
├── requirements.txt         # Dependencies
├── README.md               # Project documentation
├── CONTRIBUTING.md         # This file
└── LICENSE                 # MIT License
```

## 🎯 Areas for Contribution

### High Priority

-   [ ] Add unit tests
-   [ ] Improve error handling
-   [ ] Add more file format support
-   [ ] Performance optimization for large files

### Medium Priority

-   [ ] Add configuration file support
-   [ ] Implement logging to file
-   [ ] Add progress bar for individual sheets
-   [ ] Create installer packages

### Low Priority

-   [ ] Add dark theme support
-   [ ] Internationalization for more languages
-   [ ] Add data validation options
-   [ ] Create web-based version

## 📞 Getting Help

If you need help:

1. **Check the README** and existing documentation
2. **Search closed issues** for similar problems
3. **Ask questions** in new issues with the "question" label
4. **Join discussions** in existing issues

## 🏆 Recognition

Contributors will be:

-   Listed in the project's contributors section
-   Mentioned in release notes for significant contributions
-   Given appropriate credit in commit messages and pull requests

## 📄 License

By contributing, you agree that your contributions will be licensed under the MIT License.

---

Thank you for contributing to Excel Sheets Consolidator! 🎉
