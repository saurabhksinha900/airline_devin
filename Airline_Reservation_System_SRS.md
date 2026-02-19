# Software Requirements Specification (SRS)

## Airline Reservation System - Reservation Form

| Document Attribute | Details |
|--------------------|---------|
| **Document Title** | Software Requirements Specification - Airline Reservation System |
| **Version** | 1.0 |
| **Date** | 2026-02-19 |
| **Source Artifact** | FRMRESERVATION.frm (VB6 Form) |
| **Status** | Draft |

---

## Table of Contents

1. [Introduction](#1-introduction)
2. [Functional Requirements](#2-functional-requirements)
3. [Data Requirements](#3-data-requirements)
4. [Database Requirements](#4-database-requirements)
5. [User Interface Requirements](#5-user-interface-requirements)
6. [Non-Functional Requirements](#6-non-functional-requirements)
7. [Appendix](#7-appendix)

---

## 1. Introduction

### 1.1 Purpose

This Software Requirements Specification (SRS) document describes the functional and non-functional requirements for the **Airline Reservation System - Reservation Form** module. The document is derived from analysis of the VB6 form source code (`FRMRESERVATION.frm`) and the corresponding user interface screenshot. It serves as a baseline for design, development, testing, and future modernization or migration efforts.

### 1.2 Scope

The Reservation Form is a single-form VB6 desktop application module responsible for creating, viewing, editing, deleting, navigating, searching, and printing airline reservation records. It interacts with a backend ODBC database (DSN: `AIRLINE`) comprising multiple related tables. The form manages both reservation metadata (flight details, fares, class) and passenger information (name, address, passport, status).

### 1.3 System Overview

The Airline Reservation System is a Windows desktop application built using **Microsoft Visual Basic 6.0**. The Reservation Form (`frmReservation`) is one of the core transactional forms in the system. It supports the full lifecycle of a reservation record:

- **Creation** of new reservations with auto-generated PNR numbers and system-dated reservation timestamps
- **Persistence** of reservation data with comprehensive field validation
- **Modification** of existing reservation records
- **Deletion** of records with role-based (admin-only) access control
- **Navigation** through records sequentially (first, next, previous, last) with automatic skipping of cancelled records
- **Search** by PNR number
- **Printing** of reservation details via Crystal Reports
- **Cancellation** of in-progress operations and application exit

The system uses an **ODBC Data Source Name (DSN)** named `AIRLINE` to connect to the underlying relational database.

### 1.4 Definitions and Acronyms

| Term | Definition |
|------|-----------|
| **PNR** | Passenger Name Record - a unique alphanumeric identifier for each reservation |
| **DSN** | Data Source Name - ODBC connection identifier |
| **ODBC** | Open Database Connectivity |
| **VB6** | Microsoft Visual Basic 6.0 |
| **SRS** | Software Requirements Specification |
| **CRUD** | Create, Read, Update, Delete |

### 1.5 References

- VB6 Form Source: `FRMRESERVATION.frm`
- UI Screenshot: `airline_res.png`
- Database DSN: `AIRLINE`

---

## 2. Functional Requirements

### 2.1 Reservation Creation (ADD)

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-001 |
| **Trigger** | User clicks the **ADD** button |
| **Priority** | High |

**Description:**
Initiates the creation of a new reservation record by preparing the form for data entry.

**Preconditions:**
- The form is in browse/view mode (not already in add or edit mode).

**Processing Logic:**
1. Clear all data entry fields on the form.
2. Auto-generate the next **PNR Number** by querying the maximum existing PNR from the `RESERVATION` table and incrementing it by one.
3. Auto-populate the **Reservation Date** field with the current system date.
4. Unlock (enable) all data entry fields to allow user input.
5. Set focus to the first editable field (Flight Date).
6. Place the form in "Add" mode.

**Postconditions:**
- The form is in data entry mode with a new PNR number and current date pre-filled.
- All editable fields are unlocked and ready for input.

---

### 2.2 Record Saving (SAVE)

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-002 |
| **Trigger** | User clicks the **SAVE** button |
| **Priority** | High |

**Description:**
Validates all form fields and persists the reservation record to the database.

**Preconditions:**
- The form is in "Add" or "Edit" mode.
- All mandatory fields are populated.

**Validation Rules (executed sequentially; first failure halts save):**

| # | Field | Validation Rule | Error Message Pattern |
|---|-------|----------------|----------------------|
| 1 | Flight Date | Must not be empty | "Please Enter Flight Date" |
| 2 | Flight No | Must not be empty | "Please Enter Flight No" |
| 3 | Origin Dest | Must not be empty | "Please Enter Origin Dest" |
| 4 | Class | Must not be empty / must be selected | "Please Enter Class" |
| 5 | Branch Code | Must not be empty / must be selected | "Please Enter Branch Code" |
| 6 | Ticket Fare | Must not be empty | "Please Enter Ticket Fare" |
| 7 | Service Code | Must not be empty | "Please Enter Service Code" |
| 8 | Flight Type | Must not be empty / must be selected | "Please Enter Flight Type" |
| 9 | Total Fare | Must not be empty | "Please Enter Total Fare" |
| 10 | Passenger Name | Must not be empty | "Please Enter Passenger Name" |
| 11 | Passenger Address | Must not be empty | "Please Enter Passenger Address" |
| 12 | Passport No | Must not be empty | "Please Enter Passport No" |
| 13 | Passenger Status | Must not be empty / must be selected | "Please Enter Passenger Status" |

**Processing Logic:**
1. Execute all validation rules in order. If any field fails validation, display an error message (MsgBox) and set focus to the offending field. Abort save.
2. If in **Add mode**: Execute an `INSERT INTO RESERVATION` SQL statement with all field values.
3. If in **Edit mode**: Execute an `UPDATE RESERVATION SET ... WHERE PNR_NO = <current PNR>` SQL statement.
4. Display a success confirmation message to the user.
5. Lock all data entry fields (return to browse mode).
6. Refresh the form to display the saved record.

**Postconditions:**
- The record is persisted in the `RESERVATION` table.
- The form returns to browse/view mode with fields locked.

---

### 2.3 Record Editing (EDIT)

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-003 |
| **Trigger** | User clicks the **EDIT** button |
| **Priority** | High |

**Description:**
Enables modification of the currently displayed reservation record.

**Preconditions:**
- A valid reservation record is currently displayed on the form.
- The form is in browse mode.

**Processing Logic:**
1. Unlock (enable) all editable data entry fields.
2. Keep the PNR Number and Reservation Date fields **locked** (read-only) - these are system-generated and must not be modified.
3. Set focus to the first editable field.
4. Place the form in "Edit" mode.

**Postconditions:**
- The form is in edit mode; data fields (except PNR No and Reservation Date) are editable.

---

### 2.4 Record Deletion (DELETE)

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-004 |
| **Trigger** | User clicks the **DELETE** button |
| **Priority** | High |

**Description:**
Deletes (or marks as cancelled) the currently displayed reservation record. This operation is restricted to admin-level users only.

**Preconditions:**
- A valid reservation record is currently displayed.
- The form is in browse mode.

**Access Control:**
- Only users with **administrator** privileges may perform deletion.
- If a non-admin user attempts deletion, the system shall display an access-denied error message (e.g., "You are not authorized to delete records") and abort the operation.

**Processing Logic:**
1. Verify the current user's authorization level.
2. If unauthorized, display an error message and abort.
3. If authorized, display a confirmation dialog (e.g., "Are you sure you want to delete this record?").
4. If the user confirms:
   a. Execute a `DELETE FROM RESERVATION WHERE PNR_NO = <current PNR>` SQL statement, or alternatively mark the record status as "Cancelled" via an `UPDATE` statement.
   b. Display a success confirmation message.
   c. Navigate to the next available (non-cancelled) record, or to the first record if no next record exists.
5. If the user cancels the confirmation, abort the operation.

**Postconditions:**
- The record is removed or marked as cancelled in the database.
- The form displays the next available record.

---

### 2.5 Record Navigation

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-005 |
| **Trigger** | User clicks FIRST, NEXT, PREVIOUS, or LAST button |
| **Priority** | High |

**Description:**
Allows the user to navigate sequentially through reservation records in the database.

#### 2.5.1 FIRST Record (FR-005a)

- Retrieves and displays the **first** reservation record from the `RESERVATION` table (ordered by PNR number or insertion order).
- If the first record is a cancelled record, automatically skip to the next non-cancelled record.
- If at the first record already, display an informational message: "You are already at the First Record."

#### 2.5.2 NEXT Record (FR-005b)

- Retrieves and displays the **next** reservation record relative to the currently displayed record.
- Skip any records with a cancelled status; continue forward until a non-cancelled record is found.
- If already at the last non-cancelled record, display an informational message: "You are already at the Last Record."

#### 2.5.3 PREVIOUS Record (FR-005c)

- Retrieves and displays the **previous** reservation record relative to the currently displayed record.
- Skip any records with a cancelled status; continue backward until a non-cancelled record is found.
- If already at the first non-cancelled record, display an informational message: "You are already at the First Record."

#### 2.5.4 LAST Record (FR-005d)

- Retrieves and displays the **last** reservation record from the `RESERVATION` table.
- If the last record is a cancelled record, automatically skip backward to the previous non-cancelled record.
- If at the last record already, display an informational message: "You are already at the Last Record."

**Cancelled Record Skipping Logic:**
- All navigation operations must automatically skip records where the status is "Cancelled."
- Only active records (Confirm, Waiting) are displayed during navigation.

**Postconditions:**
- The form displays the target record with all fields populated and locked (browse mode).

---

### 2.6 Record Search (FIND)

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-006 |
| **Trigger** | User clicks the **FIND** button |
| **Priority** | Medium |

**Description:**
Allows the user to search for a specific reservation record by PNR number.

**Processing Logic:**
1. Display an input dialog (InputBox) prompting the user to enter a PNR number.
2. If the user enters a PNR number and confirms:
   a. Query the `RESERVATION` table for a record matching the entered PNR number.
   b. If a matching record is found, populate all form fields with the record data and display it.
   c. If no matching record is found, display an error message: "Record Not Found" or similar.
3. If the user cancels the input dialog, abort the search operation.

**Postconditions:**
- If found, the matching reservation record is displayed on the form in browse mode.
- If not found, the previous record remains displayed.

---

### 2.7 Print Functionality

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-007 |
| **Trigger** | User clicks the **PRINT** button |
| **Priority** | Medium |

**Description:**
Generates a printed report of the current reservation record or reservation listing.

**Processing Logic:**
1. Invoke the Crystal Reports engine (or equivalent report viewer integrated with VB6).
2. Pass the current reservation's PNR number (or applicable filter parameters) to the report.
3. Display the report in a print preview window or send directly to the default printer.

**Postconditions:**
- A formatted report is generated and presented to the user for printing.

---

### 2.8 Cancel Operation

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-008 |
| **Trigger** | User clicks the **CANCEL** button |
| **Priority** | Medium |

**Description:**
Cancels any in-progress add or edit operation and returns the form to browse mode.

**Processing Logic:**
1. Discard all unsaved changes in the form fields.
2. Lock all data entry fields (return to browse mode).
3. Reload the last viewed record from the database (or restore the form to its pre-add/pre-edit state).
4. Reset the form mode flag to "Browse."

**Postconditions:**
- The form is in browse mode with the last valid record displayed.
- No data is written to the database.

---

### 2.9 Exit Application

| Attribute | Detail |
|-----------|--------|
| **Req ID** | FR-009 |
| **Trigger** | User clicks the **EXIT** button |
| **Priority** | Low |

**Description:**
Closes the Reservation Form and exits the module.

**Processing Logic:**
1. Optionally display a confirmation dialog ("Are you sure you want to exit?").
2. If confirmed (or no confirmation required), unload the form.
3. Close any open database connections or recordsets associated with the form.
4. Return to the main menu or close the application.

**Postconditions:**
- The form is closed and all associated resources are released.

---

## 3. Data Requirements

### 3.1 Reservation Details Fields

| # | Field Name | Control Type | Data Type | Max Length | Format / Constraints | Required | Editable |
|---|-----------|-------------|-----------|-----------|---------------------|----------|----------|
| 1 | Reservation Date | TextBox (Locked) | Date | N/A | System-generated; dd-MM-yyyy format; auto-populated on ADD; always read-only | Yes | No |
| 2 | PNR No | TextBox (Locked) | String/Numeric | Auto | System-generated; auto-incremented from max PNR in RESERVATION table; always read-only | Yes | No |
| 3 | Flight Date | TextBox | Date | 10 | Format: dd-MM-yyyy; must be a valid calendar date | Yes | Yes |
| 4 | Flight No | TextBox | String | 7 | Maximum 7 characters; alphanumeric; references FLIGHT_SCH table | Yes | Yes |
| 5 | Origin Dest | TextBox | String | 7 | Maximum 7 characters; typically airport code pair (e.g., "DEL-BOM") | Yes | Yes |
| 6 | Class | ComboBox (Dropdown) | String | N/A | Allowed values: **First**, **Business**, **Economic** | Yes | Yes |
| 7 | Branch Code | ComboBox (Dropdown) | String | N/A | Populated dynamically from the **BRANCH** table | Yes | Yes |
| 8 | Ticket Fare | TextBox | Numeric | 6 | Maximum 6 digits; numeric only; represents fare amount | Yes | Yes |
| 9 | Service Code | TextBox | String | 4 | Maximum 4 characters | Yes | Yes |
| 10 | Flight Type | ComboBox (Dropdown) | String | N/A | Allowed values: **International**, **Domestic** | Yes | Yes |
| 11 | Total Fare | TextBox | Numeric | 6 | Maximum 6 digits; numeric only; represents total fare amount (may include taxes/surcharges) | Yes | Yes |

### 3.2 Passenger Details Fields

| # | Field Name | Control Type | Data Type | Max Length | Format / Constraints | Required | Editable |
|---|-----------|-------------|-----------|-----------|---------------------|----------|----------|
| 1 | Passenger Name | TextBox | String | 20 | Maximum 20 characters; **alphabetic characters only** (A-Z, a-z, spaces); no digits or special characters allowed | Yes | Yes |
| 2 | Passenger Address | TextBox (Multiline) | String | 100 | Maximum 100 characters; multiline text input supported | Yes | Yes |
| 3 | Passport No | TextBox | String/Numeric | 8 | Maximum 8 characters; **numeric digits only** (0-9); no alphabetic or special characters allowed | Yes | Yes |
| 4 | Passenger Status | ComboBox (Dropdown) | String | N/A | Allowed values: **Confirm**, **Waiting** | Yes | Yes |

### 3.3 Field Validation Summary

| Field | Validation Type | Rule Description |
|-------|----------------|-----------------|
| Passenger Name | Character restriction | Only alphabetic characters (A-Z, a-z) and spaces permitted. Reject on KeyPress if non-alpha character entered. |
| Passport No | Character restriction | Only numeric digits (0-9) permitted. Reject on KeyPress if non-numeric character entered. |
| Flight No | Length restriction | Maximum 7 characters enforced via MaxLength property. |
| Origin Dest | Length restriction | Maximum 7 characters enforced via MaxLength property. |
| Ticket Fare | Length restriction | Maximum 6 characters enforced via MaxLength property. |
| Service Code | Length restriction | Maximum 4 characters enforced via MaxLength property. |
| Total Fare | Length restriction | Maximum 6 characters enforced via MaxLength property. |
| Passenger Name | Length restriction | Maximum 20 characters enforced via MaxLength property. |
| Passenger Address | Length restriction | Maximum 100 characters enforced via MaxLength property. |
| Passport No | Length restriction | Maximum 8 characters enforced via MaxLength property. |
| Flight Date | Format validation | Must conform to dd-MM-yyyy date format. |
| All mandatory fields | Presence check | Must not be empty at time of save. |

### 3.4 Field Locking Behavior

| Form Mode | PNR No | Reservation Date | All Other Fields |
|-----------|--------|-----------------|-----------------|
| Browse | Locked | Locked | Locked |
| Add | Locked | Locked | Unlocked |
| Edit | Locked | Locked | Unlocked |

---

## 4. Database Requirements

### 4.1 Database Connection

| Attribute | Value |
|-----------|-------|
| **Connection Method** | ODBC |
| **Data Source Name (DSN)** | AIRLINE |
| **Connection Type** | System DSN or User DSN configured on the client machine |

### 4.2 Database Tables

The Reservation Form interacts with the following database tables:

#### 4.2.1 RESERVATION (Primary Table)

This is the main transactional table for storing reservation records.

| Column Name (Estimated) | Data Type | Description |
|--------------------------|-----------|-------------|
| PNR_NO | VARCHAR / NUMBER | Primary Key; unique Passenger Name Record number; auto-generated |
| RESERVATION_DATE | DATE | Date when the reservation was created; system-generated |
| FLIGHT_DATE | DATE | Scheduled date of the flight |
| FLIGHT_NO | VARCHAR(7) | Flight number identifier |
| ORIGIN_DEST | VARCHAR(7) | Origin and destination airport code pair |
| CLASS | VARCHAR(10) | Travel class: First / Business / Economic |
| BRANCH_CODE | VARCHAR | Branch office code; foreign key to BRANCH table |
| TICKET_FARE | NUMBER(6) | Base ticket fare amount |
| SERVICE_CODE | VARCHAR(4) | Service charge or tax code |
| FLIGHT_TYPE | VARCHAR(15) | International or Domestic |
| TOTAL_FARE | NUMBER(6) | Total fare amount including all charges |
| PASSENGER_NAME | VARCHAR(20) | Full name of the passenger |
| PASSENGER_ADDRESS | VARCHAR(100) | Postal address of the passenger |
| PASSPORT_NO | VARCHAR(8) | Passport number of the passenger |
| PASSENGER_STATUS | VARCHAR(10) | Reservation status: Confirm / Waiting / Cancelled |

#### 4.2.2 BRANCH (Lookup Table)

| Purpose | Provides branch office codes for the Branch Code dropdown |
|---------|----------------------------------------------------------|
| **Usage** | Populated into the Branch Code ComboBox at form load |
| **Key Column** | BRANCH_CODE (or equivalent) |
| **Relationship** | Referenced by RESERVATION.BRANCH_CODE |

#### 4.2.3 FLIGHT_SCH (Flight Schedule - Reference Table)

| Purpose | Contains flight schedule information |
|---------|--------------------------------------|
| **Usage** | Referenced for flight number validation or lookup |
| **Key Column** | FLIGHT_NO (or equivalent) |
| **Relationship** | Referenced by RESERVATION.FLIGHT_NO |

#### 4.2.4 FARE (Fare Table - Reference Table)

| Purpose | Contains fare information for different routes and classes |
|---------|----------------------------------------------------------|
| **Usage** | May be used to auto-populate or validate Ticket Fare and Total Fare |
| **Key Column** | Composite key (FLIGHT_NO, CLASS, FLIGHT_TYPE, or equivalent) |
| **Relationship** | Referenced during fare calculation or validation |

#### 4.2.5 FLIGHT (Flight Master - Reference Table)

| Purpose | Master table of flight information |
|---------|-------------------------------------|
| **Usage** | Contains master flight data (airline, aircraft type, etc.) |
| **Key Column** | FLIGHT_NO (or equivalent) |
| **Relationship** | Parent table for FLIGHT_SCH and FARE |

### 4.3 Entity-Relationship Summary

```
BRANCH ──────────────┐
                     │ (1:M)
                     v
FLIGHT ──> FLIGHT_SCH ──> RESERVATION <── FARE
  │                          ^
  │                          │
  └──────────────────────────┘
```

- **RESERVATION** references **BRANCH** via BRANCH_CODE (many reservations per branch).
- **RESERVATION** references **FLIGHT_SCH** via FLIGHT_NO (many reservations per scheduled flight).
- **FARE** provides pricing data referenced during reservation creation.
- **FLIGHT** is the master table for flight definitions.

### 4.4 SQL Operations Summary

| Operation | SQL Type | Target Table | Trigger |
|-----------|----------|-------------|---------|
| Load Branch Codes | SELECT | BRANCH | Form Load |
| Generate PNR | SELECT MAX(PNR_NO) | RESERVATION | ADD button |
| Create Record | INSERT | RESERVATION | SAVE (Add mode) |
| Update Record | UPDATE | RESERVATION | SAVE (Edit mode) |
| Delete Record | DELETE / UPDATE | RESERVATION | DELETE button |
| Navigate Records | SELECT (with ORDER BY) | RESERVATION | FIRST/NEXT/PREV/LAST |
| Search Record | SELECT WHERE PNR_NO = ? | RESERVATION | FIND button |
| Load Record Data | SELECT | RESERVATION | Navigation / Search |

---

## 5. User Interface Requirements

### 5.1 Form Layout Overview

| Attribute | Value |
|-----------|-------|
| **Form Title** | Reservation (or "Airline Reservation") |
| **Form Type** | Single Document Interface (SDI) |
| **Form Style** | Fixed Dialog / Fixed Single border (non-resizable) |
| **Background** | Standard Windows form background |

### 5.2 UI Sections and Groupings

The form is organized into the following visual sections:

#### 5.2.1 Header Section
- **Form Title Label**: Displays "Reservation" or "Airline Reservation" as a header label at the top of the form.

#### 5.2.2 Reservation Details Group (Frame)
A labeled frame/group box titled **"Reservation Details"** containing:

| Row | Field Label | Control | Position |
|-----|------------|---------|----------|
| 1 | Reservation Date | TextBox (Locked) | Top-left area |
| 2 | PNR No | TextBox (Locked) | Adjacent to Reservation Date |
| 3 | Flight Date | TextBox | Below Reservation Date |
| 4 | Flight No | TextBox | Below PNR No |
| 5 | Origin Dest | TextBox | Below Flight Date |
| 6 | Class | ComboBox | Below Flight No |
| 7 | Branch Code | ComboBox | Below Origin Dest |
| 8 | Ticket Fare | TextBox | Below Class |
| 9 | Service Code | TextBox | Below Branch Code |
| 10 | Flight Type | ComboBox | Below Ticket Fare |
| 11 | Total Fare | TextBox | Below Service Code |

#### 5.2.3 Passenger Details Group (Frame)
A labeled frame/group box titled **"Passenger Details"** containing:

| Row | Field Label | Control | Position |
|-----|------------|---------|----------|
| 1 | Passenger Name | TextBox | Top of passenger section |
| 2 | Passenger Address | TextBox (Multiline) | Below Passenger Name; taller height for multiline |
| 3 | Passport No | TextBox | Below Passenger Address |
| 4 | Passenger Status | ComboBox | Below Passport No |

#### 5.2.4 Action Buttons Section
A row (or rows) of command buttons, typically positioned at the bottom or right side of the form:

| Button | Caption | Shortcut | Description |
|--------|---------|----------|-------------|
| ADD | "ADD" / "&Add" | Alt+A | Initiate new reservation |
| SAVE | "SAVE" / "&Save" | Alt+S | Save current record |
| EDIT | "EDIT" / "&Edit" | Alt+E | Enable editing |
| DELETE | "DELETE" / "&Delete" | Alt+D | Delete current record (admin only) |
| FIND | "FIND" / "&Find" | Alt+F | Search by PNR |
| PRINT | "PRINT" / "&Print" | Alt+P | Print reservation |
| FIRST | "\|<" or "First" | N/A | Navigate to first record |
| PREVIOUS | "<" or "Previous" | N/A | Navigate to previous record |
| NEXT | ">" or "Next" | N/A | Navigate to next record |
| LAST | ">\|" or "Last" | N/A | Navigate to last record |
| CANCEL | "CANCEL" / "&Cancel" | Alt+C | Cancel current operation |
| EXIT | "EXIT" / "E&xit" | Alt+X | Close the form |

### 5.3 Control Behavior

| Behavior | Description |
|----------|-------------|
| **Initial State** | On form load, all fields are locked (browse mode). The first non-cancelled reservation record is displayed. Branch Code combo is populated from BRANCH table. |
| **Add Mode** | All fields except PNR No and Reservation Date are unlocked. PNR and date are auto-populated. |
| **Edit Mode** | All fields except PNR No and Reservation Date are unlocked. Current record values remain populated. |
| **Browse Mode** | All fields are locked (read-only). Navigation and search buttons are active. |
| **ComboBox Style** | Dropdown List (Style = 2) - user must select from predefined values; free text entry is not permitted. |
| **Multiline TextBox** | Passenger Address uses a multiline TextBox with vertical scrollbar. |
| **Tab Order** | Fields follow a logical top-to-bottom, left-to-right tab order within each group. |

### 5.4 Error Message Display

- All validation and error messages are displayed using standard **VB6 MsgBox** dialogs.
- Messages use the **vbExclamation** or **vbCritical** icon style for errors.
- Messages use the **vbInformation** icon style for informational notifications (e.g., navigation boundaries).
- After dismissing an error message, focus returns to the offending field.

---

## 6. Non-Functional Requirements

### 6.1 Input Validation

| Req ID | Requirement | Description |
|--------|-------------|-------------|
| NFR-001 | Real-time character filtering | Passenger Name field rejects non-alphabetic characters at the keystroke level (KeyPress event). Invalid keystrokes are suppressed (KeyAscii = 0). |
| NFR-002 | Real-time character filtering | Passport No field rejects non-numeric characters at the keystroke level (KeyPress event). Invalid keystrokes are suppressed (KeyAscii = 0). |
| NFR-003 | Maximum length enforcement | All text fields enforce maximum character length via the MaxLength property of the TextBox control, preventing over-length input. |
| NFR-004 | Mandatory field validation | All fields are validated for non-empty values before any save operation. Validation is performed sequentially; the first failing field triggers an error and receives focus. |
| NFR-005 | Date format validation | Flight Date must conform to dd-MM-yyyy format. Invalid dates are rejected at save time. |

### 6.2 Error Handling

| Req ID | Requirement | Description |
|--------|-------------|-------------|
| NFR-006 | Database error handling | All database operations (INSERT, UPDATE, DELETE, SELECT) include error handling to catch and display database connectivity or SQL errors gracefully. |
| NFR-007 | User-friendly error messages | Error messages are descriptive and indicate the specific field or action that caused the error. |
| NFR-008 | Graceful degradation | If the database connection fails, the form displays an appropriate error message rather than crashing. |
| NFR-009 | Navigation boundary handling | Attempting to navigate beyond the first or last record displays an informational message rather than causing an error. |

### 6.3 Security

| Req ID | Requirement | Description |
|--------|-------------|-------------|
| NFR-010 | Role-based access control | The DELETE function is restricted to administrator-level users only. Non-admin users receive an "unauthorized" message when attempting deletion. |
| NFR-011 | Data integrity | PNR Number and Reservation Date are system-generated and cannot be manually edited, ensuring data integrity. |
| NFR-012 | Field locking | Fields are locked in browse mode to prevent accidental data modification. |

### 6.4 Performance

| Req ID | Requirement | Description |
|--------|-------------|-------------|
| NFR-013 | Response time | Form load, record navigation, and search operations should complete within 2 seconds under normal database load. |
| NFR-014 | Connection management | Database connections should be opened when needed and closed promptly after use to avoid resource leaks. |

### 6.5 Usability

| Req ID | Requirement | Description |
|--------|-------------|-------------|
| NFR-015 | Consistent UI layout | Field labels are consistently aligned with their corresponding input controls. Related fields are visually grouped using frame controls. |
| NFR-016 | Keyboard accessibility | Buttons support keyboard shortcuts (Alt + underlined letter). Tab order follows a logical sequence through all controls. |
| NFR-017 | Visual feedback | The form provides clear visual indication of the current mode (Add/Edit/Browse) through field lock/unlock state. |

### 6.6 Compatibility

| Req ID | Requirement | Description |
|--------|-------------|-------------|
| NFR-018 | Runtime environment | The application requires the VB6 runtime (MSVBVM60.DLL) and associated COM components. |
| NFR-019 | ODBC driver | An appropriate ODBC driver must be installed and the "AIRLINE" DSN must be configured on the client machine. |
| NFR-020 | Crystal Reports | Crystal Reports runtime must be installed for the print functionality. |
| NFR-021 | Operating System | Compatible with Microsoft Windows (XP/7/8/10/11 with VB6 runtime support). |

---

## 7. Appendix

### 7.1 Form Mode State Machine

```
                  ┌──────────┐
       Form Load  │          │
      ──────────> │  BROWSE  │ <─── CANCEL / SAVE
                  │          │
                  └──┬───┬───┘
                     │   │
              ADD    │   │  EDIT
              ───────┘   └────────
              │                   │
              v                   v
         ┌─────────┐       ┌──────────┐
         │   ADD   │       │   EDIT   │
         │  MODE   │       │   MODE   │
         └────┬────┘       └────┬─────┘
              │                  │
              │    SAVE          │    SAVE
              └───────┐    ┌────┘
                      v    v
                  ┌──────────┐
                  │  BROWSE  │
                  └──────────┘
```

### 7.2 Button State Matrix

| Button | Browse Mode | Add Mode | Edit Mode |
|--------|-------------|----------|-----------|
| ADD | Enabled | Disabled | Disabled |
| SAVE | Disabled | Enabled | Enabled |
| EDIT | Enabled | Disabled | Disabled |
| DELETE | Enabled (admin) | Disabled | Disabled |
| FIND | Enabled | Disabled | Disabled |
| PRINT | Enabled | Disabled | Disabled |
| FIRST | Enabled | Disabled | Disabled |
| PREVIOUS | Enabled | Disabled | Disabled |
| NEXT | Enabled | Disabled | Disabled |
| LAST | Enabled | Disabled | Disabled |
| CANCEL | Disabled | Enabled | Enabled |
| EXIT | Enabled | Enabled | Enabled |

### 7.3 Combo Box Values

| ComboBox | Values | Source |
|----------|--------|--------|
| Class | First, Business, Economic | Hard-coded in form |
| Flight Type | International, Domestic | Hard-coded in form |
| Passenger Status | Confirm, Waiting | Hard-coded in form |
| Branch Code | Dynamic list | Loaded from BRANCH table at form initialization |

### 7.4 Traceability Matrix

| Requirement | UI Element | Database Table | Validation |
|-------------|-----------|---------------|------------|
| FR-001 (ADD) | cmdAdd button | RESERVATION (SELECT MAX) | N/A |
| FR-002 (SAVE) | cmdSave button | RESERVATION (INSERT/UPDATE) | All field validations |
| FR-003 (EDIT) | cmdEdit button | N/A | N/A |
| FR-004 (DELETE) | cmdDelete button | RESERVATION (DELETE/UPDATE) | Admin auth check |
| FR-005 (NAV) | cmdFirst/Next/Prev/Last | RESERVATION (SELECT) | Cancelled record skip |
| FR-006 (FIND) | cmdFind button | RESERVATION (SELECT) | PNR existence check |
| FR-007 (PRINT) | cmdPrint button | RESERVATION (SELECT) | N/A |
| FR-008 (CANCEL) | cmdCancel button | N/A | N/A |
| FR-009 (EXIT) | cmdExit button | N/A | N/A |

---

*End of Document*
