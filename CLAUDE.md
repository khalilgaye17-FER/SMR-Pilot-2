# CLAUDE.md - SMR Pilot 2F Codebase Guide

## Repository Overview

**SMR Pilot 2F** is an Excel-based railway/metro management system built as a macro-enabled workbook. The application manages railway operations including tracks, switches, procedures, maintenance work, and service disruptions.

**Primary File:** `SMR_PILOT 2F_BU.xlsm` (560KB Excel macro-enabled workbook)
**Language:** French (primary interface and documentation language)
**Technology:** Microsoft Excel 2007+ with VBA macros (1.2MB VBA project)

---

## Repository Structure

### File Organization

```
SMR-Pilot-2/
├── SMR_PILOT 2F_BU.xlsm    # Main Excel application file
└── .git/                    # Git version control
```

### Excel Workbook Structure

The `.xlsm` file contains 21 worksheets organized into functional areas:

#### Core Operations Sheets
- **POV** - Point of View/Overview dashboard
- **Itineraires** - Route/itinerary management
- **Procedures_Master** - Master procedures registry
- **P001_Logigramme** - Flowchart/process diagram

#### Data Management
- **Data** - Core data storage
- **Dependances** - System dependencies and relationships
- **Voies** - Track definitions and configurations
- **Voie_Compositions** - Track composition details
- **Liste_Elements** - Element catalog/registry
- **Catalogue_Travaux** - Works/maintenance catalog

#### Operations & Agents
- **Agents** - Personnel/agent management
- **Remise_Service** - Service restoration procedures

#### Logging & History
- **Log_NotesService** - Service notes and logs
- **Log_Derangements** - Disruption/malfunction logs
- **Historique_Procedures** - Procedure history
- **Historique_OL** - OL (Operations Log?) history
- **Historique_Travaux** - Works history
- **Historique_Manoeuvres** - Maneuvers history

#### Archives
- **Archive_Manoeuvres** - Archived maneuvers
- **Archive_Travaux** - Archived works/maintenance
- **Archive_OL** - Archived OL records

### VBA Components

The workbook contains a substantial VBA project (`xl/vbaProject.bin` - 1.2MB) that likely includes:
- Business logic and automation
- Data validation and processing
- User interface enhancements
- Report generation
- Data import/export functionality

**Note:** VBA code is stored in binary format within the Excel file and requires special tools to extract/version control.

---

## Key Domain Concepts

### Railway Elements

The system manages various railway infrastructure components:

- **Voies (Tracks):** V3A, V3B, V3C, V3D, V5A, V5B, V5C, V7A, V7B, V13A, V13B, V15A, V17A, V17B, V19A, V19B
- **Special Tracks:** VTEF, VTCA, VTCB, VTBA, VTBB
- **Aiguillages (Switches/Points):** Aig_8040, Aig_8042, Aig_8044, Aig_8046, Aig_8048, Aig_8049, Aig_8050, Aig_8051, Aig_8052

### French Terminology

Key terms used throughout the application:
- **Voies** - Tracks/rails
- **Aiguillage (Aig)** - Railway switch/point
- **Itinéraires** - Routes/itineraries
- **Procédures** - Procedures
- **Manoeuvres** - Maneuvers/operations
- **Travaux** - Works/maintenance
- **Dérangements** - Disruptions/malfunctions
- **Remise en service** - Service restoration
- **Historique** - History/logs
- **Archive** - Archive

---

## Development Workflow

### Working with Excel-Based Repositories

#### Challenges
1. **Binary Format:** `.xlsm` files are ZIP archives containing XML and binary data
2. **Merge Conflicts:** Difficult to resolve conflicts in binary files
3. **Version Control:** Changes aren't easily visible in git diffs
4. **VBA Code:** Stored in binary format, not human-readable in git

#### Best Practices

**Making Changes:**
1. Always create a backup before modifying the Excel file
2. Document changes in commit messages with detail
3. Test thoroughly before committing
4. Consider extracting VBA code for version control

**Git Operations:**
```bash
# Check file changes (will show binary delta)
git status
git diff --stat

# Commit with descriptive message
git add "SMR_PILOT 2F_BU.xlsm"
git commit -m "Update: Brief description of Excel changes"

# Push to feature branch
git push -u origin <branch-name>
```

**Branching Strategy:**
- Always work on feature branches starting with `claude/`
- Branch names must end with the session ID
- Never push directly to main/master
- Create clear, descriptive branch names

---

## Working with VBA Macros

### Accessing VBA Code

To view/edit VBA macros:
1. Open the Excel file in Microsoft Excel
2. Press `Alt+F11` to open the VBA Editor
3. View modules, forms, and class modules in the Project Explorer

### VBA Best Practices

When modifying VBA code:
- Add comments explaining complex logic
- Use meaningful variable names
- Follow existing naming conventions
- Test macros thoroughly before saving
- Backup the file before major changes

### Security Considerations

- Enable macros carefully (only from trusted sources)
- Review macro security settings in Excel
- Be aware of macro-enabled file restrictions in different environments

---

## AI Assistant Guidelines

### Understanding the Codebase

1. **Cannot directly read VBA code** - VBA is stored in binary format within the Excel file
2. **Limited diff visibility** - Excel file changes appear as binary diffs in git
3. **Structure analysis** - Can analyze XML structure by unzipping the `.xlsm` file
4. **Content extraction** - Can extract worksheet data and structure using command-line tools

### Recommended Approach for Analysis

```bash
# List workbook contents
unzip -l "SMR_PILOT 2F_BU.xlsm"

# Extract worksheet names
unzip -p "SMR_PILOT 2F_BU.xlsm" xl/workbook.xml | grep 'name='

# View shared strings (cell content)
unzip -p "SMR_PILOT 2F_BU.xlsm" xl/sharedStrings.xml

# Extract specific worksheet
unzip -p "SMR_PILOT 2F_BU.xlsm" xl/worksheets/sheet1.xml
```

### Making Changes

**Direct Excel Modifications:**
- ❌ Cannot directly edit the Excel file programmatically without Excel/specialized libraries
- ✅ Can provide VBA code snippets for manual insertion
- ✅ Can analyze extracted XML for data validation
- ✅ Can document changes and create instructions

**Recommended Workflow:**
1. Analyze current structure using extraction tools
2. Provide detailed instructions for manual changes
3. Supply VBA code snippets ready to paste into VBA Editor
4. Document all changes thoroughly
5. Commit with comprehensive commit messages

### Questions to Ask Users

When working with this codebase, consider asking:
- "Should I extract the VBA code for version control?"
- "Do you have Excel available to test macro changes?"
- "Would you like me to provide step-by-step instructions for manual changes?"
- "Should we consider exporting data to separate CSV/JSON files?"
- "Are there specific sheets or macros you need help with?"

---

## Common Operations

### Extracting VBA Code

To extract VBA for version control (requires tools):

**Using olevba (Python tool):**
```bash
pip install oletools
olevba "SMR_PILOT 2F_BU.xlsm" > vba_code.txt
```

**Using Excel VBA Export:**
1. Open VBA Editor (Alt+F11)
2. Right-click each module
3. Select "Export File..."
4. Save as `.bas`, `.cls`, or `.frm` files

### Data Analysis

Extract data from specific worksheets:
```bash
# Extract all worksheet data
unzip -d extracted "SMR_PILOT 2F_BU.xlsm"

# View specific worksheet
cat extracted/xl/worksheets/sheet1.xml | xmllint --format -
```

### Testing Changes

1. Open the modified Excel file
2. Enable macros if prompted
3. Test all affected functionality
4. Verify data integrity
5. Check for macro errors (Alt+F11, Debug menu)

---

## Architecture Patterns

### Data Flow

```
User Input (Excel UI)
    ↓
VBA Macros (Business Logic)
    ↓
Worksheet Data (Storage)
    ↓
Reports/Logs (Output)
```

### Sheet Relationships

- **Master sheets** (Procedures_Master, Data) serve as central registries
- **Log sheets** capture time-series events
- **Archive sheets** store historical records
- **Composition sheets** define relationships between elements

---

## Troubleshooting

### Common Issues

**File Won't Open:**
- Check for file corruption
- Verify Excel version compatibility (2007+)
- Check macro security settings

**Macros Not Running:**
- Enable macros in Excel Trust Center
- Check for VBA compilation errors
- Verify all references are available

**Git Merge Conflicts:**
- Excel files cannot be automatically merged
- Keep one version and manually reapply changes
- Consider using separate files for different features

### Recovery

If the Excel file becomes corrupted:
1. Restore from git history: `git checkout HEAD~1 -- "SMR_PILOT 2F_BU.xlsm"`
2. Use Excel's built-in repair feature
3. Extract data from XML if file is partially readable

---

## Future Considerations

### Potential Improvements

1. **VBA Export Strategy** - Regularly export VBA code to text files for better version control
2. **Data Separation** - Consider separating data from logic (database backend)
3. **Documentation** - Add worksheet documentation and data dictionaries
4. **Testing** - Implement automated testing for VBA macros
5. **Modernization** - Consider migrating to web-based or standalone application

### Version Control Enhancement

Consider tools for better Excel version control:
- **xltrail** - Excel version control and diff tool
- **git-xl** - Git hooks for Excel files
- **Spreadsheet Compare** - Microsoft Office tool for comparing Excel files

---

## Resources

### Useful Commands

```bash
# View file info
file "SMR_PILOT 2F_BU.xlsm"

# Check file size
ls -lh "SMR_PILOT 2F_BU.xlsm"

# List all sheets
unzip -p "SMR_PILOT 2F_BU.xlsm" xl/workbook.xml | grep -o 'name="[^"]*"'

# Extract entire workbook
unzip "SMR_PILOT 2F_BU.xlsm" -d workbook_contents/
```

### External Tools

- **Python openpyxl** - Read/write Excel files programmatically
- **Python xlwings** - Python-Excel integration
- **VBA-IDE** - Version control for VBA
- **olevba** - VBA code extraction and analysis

---

## Contact & Support

For questions about this codebase:
1. Review the Excel file documentation (if embedded)
2. Check VBA code comments for implementation details
3. Examine sheet structures and relationships
4. Reference this CLAUDE.md for architectural guidance

---

## Changelog

### 2025-11-21 - Initial Documentation
- Created comprehensive CLAUDE.md
- Documented 21 worksheets and their purposes
- Identified key railway domain concepts
- Established development workflows for Excel-based repository
- Provided AI assistant guidelines for working with binary Excel files

---

**Last Updated:** 2025-11-21
**Excel Version:** Microsoft Excel 2007+
**File Version:** SMR_PILOT 2F_BU.xlsm (560KB)
