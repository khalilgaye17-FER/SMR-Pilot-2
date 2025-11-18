# CLAUDE.md - AI Assistant Guide for SMR-Pilot-2

**Last Updated:** 2025-11-18
**Repository:** SMR-Pilot-2
**Project Type:** Railway Traffic Control & Operations Management System (Pilot)

---

## Table of Contents

1. [Project Overview](#project-overview)
2. [Repository Structure](#repository-structure)
3. [Domain Knowledge](#domain-knowledge)
4. [Excel File Architecture](#excel-file-architecture)
5. [Development Workflows](#development-workflows)
6. [Key Conventions](#key-conventions)
7. [Safety & Compliance](#safety--compliance)
8. [Technical Considerations](#technical-considerations)
9. [Git Workflow](#git-workflow)
10. [Security Notes](#security-notes)

---

## Project Overview

### Purpose
SMR-Pilot-2 is a **Railway Operations Management System** designed for managing track operations, train movements, switch controls, and incident response for a specific rail facility section (2F). This is a pilot/test deployment using an Excel-based application with extensive VBA automation.

### Key Capabilities
- **Real-time Track Occupancy Monitoring** - Track which trains are on which tracks
- **Route Planning & Switching** - Manage train routes and switch configurations
- **Incident Management** - Log and respond to equipment malfunctions
- **Procedure Automation** - Guided operational procedures with flowcharts
- **Personnel Management** - User authentication and access control
- **Historical Tracking** - Complete audit trail of all operations

### Project Identity
- **SMR**: Railway/Route Management System
- **PILOT**: Pilot/prototype deployment phase
- **2F**: Specific line/section identifier
- **BU**: Business Unit designation

### Project Metadata
- **Created:** 2025-09-03
- **Creator:** GAYE Pape Khalil [SETER]
- **Language:** French (all UI, documentation, and data labels)
- **Environment:** Windows-based (references C:\CTC\Procedures\)
- **File Size:** ~548 KB (60% VBA code, 40% data)

---

## Repository Structure

```
SMR-Pilot-2/
├── .git/                           # Git version control
└── SMR_PILOT 2F_BU.xlsm           # Main application file (Excel macro-enabled)
```

### Single-File Architecture
This is a **monolithic Excel application** where all code, data, and UI are contained in one .xlsm file. The file is essentially a ZIP archive containing:
- XML-based worksheet data
- VBA macro code (vbaProject.bin - 1.2 MB)
- Embedded drawings and shapes
- Form controls and printer settings

---

## Domain Knowledge

### Railway Terminology (French)

| French Term | English Translation | Context |
|-------------|---------------------|---------|
| **Voie** | Track/Line | Rail track sections (V3, V5, V7, etc.) |
| **Rame** | Train/Rolling Stock | Numbered train units (501, 503, 505) |
| **Aiguille** | Switch/Point | Track switches (Aig_8040, Aig_8041) |
| **Dérangement** | Malfunction/Breakdown | Equipment failures |
| **Décontrôle** | Loss of Control | Control system failure |
| **Itinéraire** | Route/Path | Defined paths between tracks |
| **Manoeuvre** | Operation/Movement | Train movement operations |
| **Travaux** | Work/Maintenance | Maintenance activities |
| **Occupation** | Occupancy | Track occupancy status |
| **Protections** | Protections/Safeguards | Safety systems active |

### Track States
- **Libre** - Free/Available
- **Occupé** - Occupied
- **En Transit** - In transit

### Critical Concepts

1. **Interlocking**: Switches and routes have dependencies that prevent unsafe configurations
2. **Protection Systems**: Active safeguards that must be checked before movements
3. **Procedure Criticality**: Procedures have criticality levels affecting response requirements
4. **Audit Requirements**: All operations require timestamps and operator identification

---

## Excel File Architecture

### Worksheet Organization (21 Sheets)

#### Operational Data (Current State)
- **Data** - Current track occupancy, train positions, protection status (49 rows)
  - Columns: NomVoie, Etat_Occupation, RamePresente, Protections_Actives, Position, VoieTransit, Etat_Derangement
- **POV** - Point of View dashboard/main display (75 rows × 25 columns)
  - Visual track diagram with coordinates and shape references

#### Reference/Configuration
- **Voies** - Track definitions with entry/exit points (21 tracks)
- **Itineraires** - Route definitions between track sections (20+ routes)
- **Liste_Elements** - Complete infrastructure element catalog
- **Voie_Compositions** - Track composition details
- **Dependances** - Element dependencies and relationships

#### Personnel & Access
- **Agents** - User registry with login credentials and access levels (4 users)
  - All users have "CC" access level
  - ⚠️ Passwords stored in plaintext

#### Incident Management
- **Log_Derangements** - Active malfunction log
  - Columns: ID, Installation, Description, Etat, Heure_Signalement, Heure_Fin
  - Sample incidents: Switch control failures, loss of detection
- **Procedures_Master** - Master procedure definitions
  - Example: P001 "Dérangement d'une aiguille ou de ses organes de commande"
  - Links to external PDFs and internal flowcharts
- **P001_Logigramme** - Flowchart for Procedure 001

#### Operational History (Current Period)
- **Historique_Manoeuvres** - Train movement log (currently empty)
- **Historique_Travaux** - Maintenance work log
- **Historique_Procedures** - Procedure execution log
- **Historique_OL** - Operations log

#### Archives (Historical Data)
- **Archive_Manoeuvres** - Archived train movements
- **Archive_Travaux** - Archived maintenance work
- **Archive_OL** - Archived operational logs

#### Other Sheets
- **Catalogue_Travaux** - Predefined work type catalog
- **Remise_Service** - Service handover records
- **Log_NotesService** - Service notes and annotations

### Data Flow Pattern
```
POV (Dashboard Display)
    ↓
Data Sheet (Current Operations)
    ↓
Reference Sheets (Voies, Itineraires)
    ↓
Historique_* (Current Period Logs)
    ↓
Archive_* (Historical Storage)
```

---

## Development Workflows

### Working with the Excel File

#### Reading Data
```bash
# The file is a macro-enabled Excel file
# To examine structure without Excel:
unzip -l "SMR_PILOT 2F_BU.xlsm"

# Extract specific sheets (as XML):
unzip "SMR_PILOT 2F_BU.xlsm" xl/worksheets/sheet1.xml
```

#### Modifying the File
⚠️ **Important Considerations:**

1. **VBA Code**: 60% of the file is VBA macros stored in binary format (vbaProject.bin)
   - Not visible in Git diffs
   - Requires Excel or VBA-compatible tools to modify
   - Changes to VBA are not tracked in version control

2. **Data Integrity**: All sheets are interconnected
   - Changing data in one sheet may affect calculations in others
   - Named ranges and formulas link sheets together

3. **Backup First**: Always commit current state before modifications

#### Recommended Tools
- **Excel/LibreOffice Calc**: For full editing capability
- **Python + openpyxl**: For automated data manipulation (but loses VBA)
- **Python + xlwings**: For data manipulation while preserving VBA
- **Excel Interop (Windows)**: For full programmatic access

### Adding New Features

When enhancing the system:

1. **Maintain Sheet Structure**: Don't remove or rename existing sheets
2. **Preserve Naming Conventions**: Follow ID patterns (see below)
3. **Add Archive Capability**: New operational sheets should have Archive_* counterparts
4. **Update Procedures_Master**: Document new procedures with criticality levels
5. **Test VBA Interactions**: Ensure macros still function after changes

### Testing Changes

1. **Data Validation**: Check that all foreign keys resolve (track names, route references)
2. **Formula Verification**: Ensure calculations still work across sheets
3. **VBA Testing**: Open in Excel and test macro functionality
4. **Backup Validation**: Confirm Archive_* sheets receive old data correctly

---

## Key Conventions

### Naming Patterns

#### Entity Prefixes
- **V[number][letter]** - Track/Voie identifiers (V3, V5A, V7B)
- **Aig_[number]** - Switch identifiers (Aig_8040, Aig_8041)
- **P[number]** - Procedure identifiers (P001, P002)
- **DER-[number]** - Derangement/incident IDs (DER-01, DER-02)

#### ID Schemes
```
Tracks:     V3, V3A, V3B, V5, V5A, V9A
Switches:   Aig_8040, Aig_8041, Aig_8044
Procedures: P001, P002, P003
Incidents:  DER-01, DER-02, DER-03
Routes:     [Origin]→[Destination] format
```

#### Access Levels
- **CC** - Current standard level (all 4 users have this)
- Other levels may exist but are not documented in current data

### Column Naming Conventions
- **Etat_[Context]** - State/status fields (Etat_Occupation, Etat_Derangement)
- **Heure_[Event]** - Timestamp fields (Heure_Debut, Heure_Fin, Heure_Signalement)
- **ID_[Entity]** - Identifier fields (ID_Manoeuvre, ID_Procedure)
- **Historique_** - History/log sheets
- **Archive_** - Archived historical data

### Timestamp Format
- Excel date-time format (e.g., 45964.733217592591)
- Represents days since 1900-01-01 with decimal for time
- Convert to readable format when displaying to users

### File Path References
```
C:\CTC\Procedures\[ProcedureName].pdf
```
All procedure PDFs are expected in this Windows-specific path.

---

## Safety & Compliance

### Safety-Critical System Notice
⚠️ **This system manages railway operations - errors can have safety implications**

### Key Safety Principles

1. **Procedure Integrity**
   - All procedures in Procedures_Master must be accurate
   - Criticality levels must be respected
   - Never skip or modify safety checks

2. **Interlocking Respect**
   - Track dependencies in Dependances sheet prevent unsafe movements
   - Route validations ensure switches are in correct position
   - Never bypass protection systems

3. **Audit Trail Requirements**
   - All operations must be logged with timestamps
   - Operator identification required (login tracking)
   - Historical data must be preserved in Archive_* sheets

4. **Malfunction Response**
   - Incidents must be logged immediately in Log_Derangements
   - Appropriate procedures must be followed (Procedures_Master references)
   - Resolution must be documented with end timestamps

### Compliance Considerations

- **Data Retention**: Archive sheets suggest regulatory requirements for historical data
- **Access Control**: User authentication system implies authorization requirements
- **Procedure Documentation**: External PDF links and flowcharts for compliance
- **Traceability**: Comprehensive logging across all operational activities

### When Making Changes

✅ **Do:**
- Preserve all safety-related data fields
- Maintain audit trail capabilities
- Test thoroughly before deployment
- Document procedure changes
- Keep criticality levels accurate

❌ **Don't:**
- Remove or bypass protection checks
- Modify historical data (use Archive_* sheets)
- Change core interlocking logic without domain expertise
- Skip timestamp logging
- Alter procedure criticality without authorization

---

## Technical Considerations

### File Format Details
- **Type**: OOXML (Office Open XML) ZIP archive
- **Extension**: .xlsm (macro-enabled)
- **VBA Content**: vbaProject.bin (1,245,696 bytes)
- **Shared Strings**: 411 unique text values
- **Drawing Objects**: 2 drawing files with extensive shape library (163 KB)
- **Tables**: 1 defined Excel table
- **Named Ranges**: 1 named range (Zone_d_impression - print area)

### VBA Macro Functions (Likely)
Based on file structure and size, VBA macros probably handle:
- Data validation across sheets
- User interface controls and forms
- Automated timestamp generation
- Route calculation and validation
- Protection system checks
- Incident logging automation
- Procedure flowchart navigation
- Access control enforcement

### Dependencies & External References
- **PDF Files**: External procedure documentation in C:\CTC\Procedures\
- **Printer Settings**: 11 configurations embedded
- **Control Properties**: 14 ActiveX/Form controls
- **Custom Styles**: Applied themes and formatting

### Platform Constraints
- **Windows-Specific**: Hard-coded C:\ paths
- **Excel Required**: VBA macros need Excel or compatible runtime
- **French Locale**: Decimal separators, date formats may vary by region

### Performance Considerations
- Large VBA codebase may slow Excel startup
- 21 sheets with formulas - recalculation can be slow
- Drawing objects add rendering overhead
- Consider calculation mode (manual vs automatic)

---

## Git Workflow

### Current Repository State
- **Initial Commit**: 2025-11-17 by khalilgaye17-FER
- **Commit Message**: "Add files via upload"
- **Branch Strategy**: Working on Claude AI assistant branch
- **Remote**: Local proxy environment (not public)

### Branching Convention
- **Main Branch**: (not yet established)
- **Feature Branches**: Use `claude/` prefix for AI assistant work
- **Current Branch**: `claude/claude-md-mi3zyfovaxyhzrtt-01Wfqf5GZ3MCnxLFMpkCurU8`

### Committing Changes

```bash
# Check status
git status

# Stage changes
git add "SMR_PILOT 2F_BU.xlsm"

# Commit with descriptive message
git commit -m "Descriptive message about changes"

# Push to current branch
git push -u origin claude/claude-md-mi3zyfovaxyhzrtt-01Wfqf5GZ3MCnxLFMpkCurU8
```

### Commit Message Guidelines
- Use descriptive messages explaining WHAT changed and WHY
- For data changes: "Update track occupancy data for V3-V7"
- For structural changes: "Add new Archive_Procedures sheet"
- For VBA changes: "Enhance validation logic in VBA" (note: code not visible in diff)

### Binary File Challenges
⚠️ **Excel files are binary in Git:**
- Diffs show "Binary files differ" - not human-readable
- Cannot merge conflicts automatically
- Track versions through commit messages
- Consider maintaining changelog in separate text file

### Best Practices
1. **Commit Frequently**: Each logical change should be a commit
2. **Descriptive Messages**: Explain what data or structure changed
3. **Backup Before Major Changes**: Commit clean state first
4. **Document VBA Changes**: Since VBA isn't visible in diffs, describe in commit message
5. **Version Tagging**: Consider tagging releases (v1.0, v1.1, etc.)

---

## Security Notes

### ⚠️ Security Concerns Identified

#### 1. Plaintext Password Storage
**Location**: Agents sheet
**Issue**: User passwords stored in MotDePasse column without encryption
**Risk**: Anyone with file access can view all credentials
**Recommendation**:
- Implement password hashing (bcrypt, SHA-256)
- Move to external authentication system
- Use Windows/AD integration if available

#### 2. Embedded Credentials in Git
**Issue**: Git history contains the Excel file with plaintext passwords
**Risk**: Credentials accessible in repository history
**Recommendation**:
- Rotate all passwords immediately
- Consider Git history rewrite (if repository is private)
- Add .gitignore for sensitive data if extracted to separate files

#### 3. Hard-Coded File Paths
**Location**: Procedures_Master references to C:\CTC\Procedures\
**Issue**: Exposes internal directory structure
**Risk**: Information disclosure, path traversal potential
**Recommendation**:
- Use relative paths or configuration file
- Validate all file path inputs in VBA

#### 4. Access Control
**Current State**: 4 users with "CC" level access
**Unknown**: What CC level permits, whether role segregation exists
**Recommendation**:
- Document access level permissions
- Implement role-based access control (RBAC)
- Audit logging for privileged operations

### Security Best Practices

When working with this repository:

1. **Never commit real credentials** - Use test/dummy data for development
2. **Sanitize before sharing** - Remove sensitive data before sharing repository
3. **Limit file access** - Restrict who can download the .xlsm file
4. **Regular security reviews** - Audit Agents sheet and VBA code
5. **Secure the external files** - Protect PDF procedure files in C:\CTC\Procedures\

---

## Working with AI Assistants

### What AI Assistants Should Know

1. **This is a Safety-Critical System**
   - Double-check all changes
   - Preserve safety-related fields and logic
   - Don't optimize away "redundant" checks - they may be intentional

2. **French Language Context**
   - Maintain French labels and terminology
   - Don't translate UI elements without user request
   - Understand domain-specific French railway terms

3. **VBA is Hidden**
   - Major business logic is in non-version-controlled VBA
   - Changes to sheet structure may break VBA code
   - Test in Excel after any modifications

4. **Data Relationships Matter**
   - Sheets are interconnected with formulas and lookups
   - Track names must be consistent across Data, Voies, Itineraires
   - IDs must follow existing patterns

5. **Audit Trail is Critical**
   - Never delete historical data - archive it
   - Always include timestamps
   - Preserve operator identification fields

### Recommended AI Assistant Workflow

```
1. Read CLAUDE.md (this file) thoroughly
2. Understand user request in railway domain context
3. Check if change affects safety-critical areas
4. Examine relevant sheets in Excel file
5. Plan changes respecting naming conventions
6. Make changes preserving data integrity
7. Document what changed in commit message
8. Note if VBA testing is required
```

### Common AI Assistant Tasks

#### Data Analysis
```python
# Example: Extract track occupancy data
import openpyxl
wb = openpyxl.load_workbook('SMR_PILOT 2F_BU.xlsm', keep_vba=True)
data_sheet = wb['Data']
for row in data_sheet.iter_rows(min_row=2, values_only=True):
    print(f"Track {row[0]}: {row[1]}")
```

#### Adding New Records
- Follow ID patterns (V*, Aig_*, P*, DER-*)
- Include all timestamp fields
- Update both operational and archive sheets if applicable
- Maintain French language labels

#### Extracting Information
- Use openpyxl or pandas for data extraction
- Respect sheet relationships
- Convert Excel timestamps to readable dates
- Preserve original data in file

---

## Quick Reference

### Essential Files
```
SMR_PILOT 2F_BU.xlsm - Entire application
└── (internal structure)
    ├── Data - Current operations
    ├── POV - Dashboard
    ├── Agents - User credentials ⚠️
    ├── Log_Derangements - Active incidents
    └── Procedures_Master - Operational procedures
```

### Key Contacts
- **Creator/Owner**: GAYE Pape Khalil [SETER]
- **Email**: khalilgaye17@gmail.com

### Important Paths
- **Procedure PDFs**: C:\CTC\Procedures\
- **Repository**: SMR-Pilot-2 (local proxy environment)

### Critical Sheets to Protect
- **Data** - Current operational state
- **Agents** - User access control
- **Procedures_Master** - Safety procedures
- **Log_Derangements** - Active incidents
- **All Archive_* sheets** - Regulatory compliance data

---

## Changelog

### 2025-11-18
- Initial CLAUDE.md created based on repository analysis
- Documented all 21 worksheets and their purposes
- Identified security concerns (plaintext passwords)
- Established naming conventions and workflows
- Added safety considerations for railway domain

### 2025-11-17
- Initial repository creation
- First file upload: SMR_PILOT 2F_BU.xlsm

---

## Additional Resources

### Learning Resources
- **Railway Signaling**: Understanding interlocking and protection systems
- **Excel VBA**: For understanding embedded automation
- **French Technical Terminology**: Railway operations vocabulary
- **Safety Standards**: Railway operations safety regulations (UIC, CENELEC)

### Tools
- **Excel/LibreOffice Calc**: Primary editing tool
- **Python openpyxl**: Data manipulation library (loses VBA)
- **Python xlwings**: Excel automation (preserves VBA)
- **unzip command**: Examine OOXML structure
- **olevba**: VBA code extraction and analysis

---

## Support & Questions

When you have questions:

1. **Consult this file first** - Most conventions documented here
2. **Examine similar existing data** - Follow established patterns
3. **Check Procedures_Master** - Operational procedures reference
4. **Ask domain expert** - Railway operations require specialized knowledge
5. **Test thoroughly** - Safety-critical system requires validation

---

**Document Version**: 1.0
**Created by**: Claude AI Assistant
**Maintained by**: SMR-Pilot-2 Development Team
