# Business Rules Document
## VB6 Airline Reservation System (FRMRESERVATION)

| **Document Title** | Business Rules -- Airline Reservation Form |
|---|---|
| **Application** | VB6 Airline Reservation System |
| **Source Module** | FRMRESERVATION.frm |
| **Version** | 1.0 |
| **Date** | 2026-02-19 |

---

## Table of Contents

1. [Overview](#1-overview)
2. [Data Validation Rules](#2-data-validation-rules)
3. [Auto-Generation Rules](#3-auto-generation-rules)
4. [Fare Calculation Rules](#4-fare-calculation-rules)
5. [Access Control Rules](#5-access-control-rules)
6. [Record Navigation Rules](#6-record-navigation-rules)
7. [Seat Tracking Rules](#7-seat-tracking-rules)
8. [Data Storage and Display Rules](#8-data-storage-and-display-rules)
9. [Rule Dependency Matrix](#9-rule-dependency-matrix)
10. [Appendix -- Field Reference](#appendix--field-reference)

---

## 1. Overview

This document catalogs every business rule embedded in the VB6 Airline Reservation form (`FRMRESERVATION.frm`). Each rule is assigned a unique Rule ID, described in plain language, traced back to its source code section, and annotated with dependencies or downstream implications.

The form manages the full lifecycle of airline reservation records: creating new reservations, editing existing ones, navigating through records, calculating fares, tracking seat availability, and enforcing role-based access for deletions.

---

## 2. Data Validation Rules

### BR-VAL-001: Passenger Name -- Alphabetic Characters Only

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-001 |
| **Description** | The Passenger Name field accepts only alphabetic characters (A-Z, a-z) and space characters. Any other keypress (digits, special characters) is rejected at the keystroke level. |
| **Source** | `txtPassengerName_KeyPress` event handler |
| **Mechanism** | The `KeyPress` event inspects `KeyAscii`; if the value does not fall within the ASCII ranges for A-Z (65-90), a-z (97-122), or the space character (32), `KeyAscii` is set to `0` to cancel the input. |
| **Dependencies** | None |
| **Implications** | Prevents invalid data from reaching the database; no server-side re-validation is required for character type, though length is separately enforced (see BR-VAL-009). |

---

### BR-VAL-002: Passport Number -- Numeric Characters Only

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-002 |
| **Description** | The Passport Number field accepts only numeric digits (0-9). All non-numeric keypresses are suppressed. |
| **Source** | `txtPassportNo_KeyPress` event handler |
| **Mechanism** | The `KeyPress` event inspects `KeyAscii`; if the value is outside the range 48-57 (ASCII for 0-9), `KeyAscii` is set to `0`. |
| **Dependencies** | None |
| **Implications** | Ensures passport numbers stored in the database are strictly numeric. Combined with BR-VAL-009 (max length 8), this enforces a well-formed passport number. |

---

### BR-VAL-003: All Fields Mandatory on Save

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-003 |
| **Description** | Before a reservation record is saved (INSERT or UPDATE), every input field on the form must contain a value. If any field is empty, the save operation is aborted and a message box alerts the user indicating which field is missing. |
| **Source** | `cmdSave_Click` event handler -- field-level null/empty checks |
| **Mechanism** | Sequential `If Trim(txtFieldName.Text) = "" Then` checks are performed for each field. On first failure, a `MsgBox` is displayed, focus is set to the empty field, and the subroutine exits. |
| **Dependencies** | All form text fields, combo boxes, and date fields |
| **Implications** | Guarantees database integrity by preventing partial records. The user must complete all fields before persistence is allowed. |

---

### BR-VAL-004: Passenger Address -- Auto-Uppercase Conversion

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-004 |
| **Description** | Any text entered in the Passenger Address field is automatically converted to uppercase as the user types. |
| **Source** | `txtAddress_Change` event handler |
| **Mechanism** | On each keystroke/change, the field's `.Text` property is replaced with `UCase(txtAddress.Text)`. The cursor position (`SelStart`) is preserved to avoid cursor-jump issues. |
| **Dependencies** | None |
| **Implications** | Ensures address data is stored consistently in uppercase across all records, facilitating uniform search and reporting. |

---

### BR-VAL-005: PNR Number -- Max Length 5 Characters

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-005 |
| **Description** | The PNR Number field has a maximum input length of 5 characters. |
| **Source** | Form designer property: `txtPNR.MaxLength = 5` |
| **Mechanism** | The VB6 `MaxLength` property on the TextBox control prevents the user from typing beyond 5 characters. |
| **Dependencies** | BR-AUTO-001 (PNR is auto-generated, so manual entry is typically disabled) |
| **Implications** | Limits PNR numbers to a 5-digit numeric range (max 99999), which defines the upper bound of reservation records. |

---

### BR-VAL-006: Flight Number -- Max Length 7 Characters

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-006 |
| **Description** | The Flight Number field has a maximum input length of 7 characters. |
| **Source** | Form designer property: `txtFlightNo.MaxLength = 7` |
| **Dependencies** | Linked to FLIGHT_SCH table lookup (BR-FARE-001) |
| **Implications** | Ensures flight numbers conform to the airline's code format (e.g., "AA12345"). |

---

### BR-VAL-007: Origin/Destination -- Max Length 7 Characters

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-007 |
| **Description** | Both the Origin and Destination fields have a maximum input length of 7 characters each. |
| **Source** | Form designer properties: `txtOrigin.MaxLength = 7`, `txtDest.MaxLength = 7` |
| **Dependencies** | None |
| **Implications** | Accommodates standard IATA airport codes (3 characters) and potentially city abbreviations. |

---

### BR-VAL-008: Service Code -- Max Length 4 Characters

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-008 |
| **Description** | The Service Code field has a maximum input length of 4 characters. |
| **Source** | Form designer property: `txtServiceCode.MaxLength = 4` |
| **Dependencies** | None |
| **Implications** | Service codes are short alphanumeric identifiers used for internal classification. |

---

### BR-VAL-009: Fare Fields -- Max Length 6 Characters

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-009 |
| **Description** | Both the Ticket Fare and Total Fare fields have a maximum input length of 6 characters each. |
| **Source** | Form designer properties: `txtTicketFare.MaxLength = 6`, `txtTotalFare.MaxLength = 6` |
| **Dependencies** | BR-FARE-001 (Ticket Fare is auto-populated from lookup) |
| **Implications** | Limits fare values to a maximum of 999999 (6 digits), defining the upper fare boundary in the system's currency unit. |

---

### BR-VAL-010: Passenger Name -- Max Length 20 Characters

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-010 |
| **Description** | The Passenger Name field has a maximum input length of 20 characters. |
| **Source** | Form designer property: `txtPassengerName.MaxLength = 20` |
| **Dependencies** | BR-VAL-001 (character type restriction) |
| **Implications** | Names longer than 20 characters must be abbreviated. Combined with BR-VAL-001, valid input is limited to up to 20 alphabetic/space characters. |

---

### BR-VAL-011: Passenger Address -- Max Length 100 Characters

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-011 |
| **Description** | The Passenger Address field has a maximum input length of 100 characters. |
| **Source** | Form designer property: `txtAddress.MaxLength = 100` |
| **Dependencies** | BR-VAL-004 (auto-uppercase conversion) |
| **Implications** | Addresses are stored as uppercase strings up to 100 characters. |

---

### BR-VAL-012: Passport Number -- Max Length 8 Characters

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-VAL-012 |
| **Description** | The Passport Number field has a maximum input length of 8 characters. |
| **Source** | Form designer property: `txtPassportNo.MaxLength = 8` |
| **Dependencies** | BR-VAL-002 (numeric-only restriction) |
| **Implications** | Passport numbers are strictly numeric, 8 digits maximum. Combined with BR-VAL-002, this enforces a valid numeric passport identifier. |

---

## 3. Auto-Generation Rules

### BR-AUTO-001: PNR Number Auto-Generation

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-AUTO-001 |
| **Description** | When a new reservation is created (ADD mode), the PNR Number is automatically generated by retrieving the current maximum PNR value from the reservation table and incrementing it by 1. |
| **Source** | `cmdAdd_Click` event handler; SQL query: `SELECT MAX(PNR_NO) FROM RESERVATION` |
| **Mechanism** | 1. A database query retrieves `MAX(PNR_NO)` from the RESERVATION table. 2. The result is incremented by 1. 3. The new PNR is assigned to `txtPNR.Text`. 4. The PNR field is set to read-only (`Locked = True`) so the user cannot modify the auto-generated value. |
| **Dependencies** | Database connectivity; RESERVATION table must be accessible |
| **Implications** | Ensures unique, sequential PNR numbers. If the table is empty, the first PNR defaults to 1 (or a seed value). The PNR field is non-editable to prevent conflicts. Race conditions in concurrent environments are not handled by the VB6 client (single-user assumption or DB-level locking required). |

---

### BR-AUTO-002: Reservation Date Auto-Set to Current Date

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-AUTO-002 |
| **Description** | When a new reservation is created (ADD mode), the Reservation Date field is automatically populated with the current system date. |
| **Source** | `cmdAdd_Click` event handler; assignment: `txtResDate.Text = Format(Date, "dd/mm/yyyy")` or equivalent |
| **Mechanism** | The VB6 `Date` function returns the system date, which is formatted and assigned to the Reservation Date field. The field may be locked to prevent manual modification. |
| **Dependencies** | System clock accuracy |
| **Implications** | All new reservations carry the date they were created. This field serves as an audit timestamp and may be used in reporting. Backdating is not allowed through the form. |

---

## 4. Fare Calculation Rules

### BR-FARE-001: Ticket Fare Lookup from Schedule and Fare Tables

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-FARE-001 |
| **Description** | The Ticket Fare is automatically determined by looking up the fare from the `FLIGHT_SCH` (Flight Schedule) and `FARE` tables based on the selected Flight Number and Class of travel. |
| **Source** | Fare retrieval logic triggered on Flight Number or Class selection change; SQL query joins FLIGHT_SCH and FARE tables. |
| **Mechanism** | 1. When the user selects/enters a Flight Number and a Class (First/Business/Economic), a SQL query is executed. 2. The query joins `FLIGHT_SCH` with `FARE` to retrieve the applicable fare. 3. The result is populated into the Ticket Fare field. 4. If no matching fare record is found, the user is notified. |
| **Dependencies** | FLIGHT_SCH table, FARE table, valid Flight Number (BR-VAL-006), Class selection |
| **Implications** | Fare is centrally managed in the database, preventing manual fare entry errors. Any changes to fare structures must be updated in the FARE table. |

---

### BR-FARE-002: First Class Fare Tier

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-FARE-002 |
| **Description** | When the travel class is "First Class" (stored as 'F'), the highest fare tier is applied from the FARE table for the given flight. |
| **Source** | Class selection handler; FARE table column for First Class fare |
| **Mechanism** | The Class combo box selection maps "First Class" to the database code 'F'. The fare lookup query filters on this code to retrieve the First Class fare amount. |
| **Dependencies** | BR-FARE-001, BR-STORE-001 (class code mapping) |
| **Implications** | First Class bookings carry the premium fare and affect revenue reporting. |

---

### BR-FARE-003: Business Class Fare Tier

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-FARE-003 |
| **Description** | When the travel class is "Business Class" (stored as 'B'), the mid-tier fare is applied from the FARE table for the given flight. |
| **Source** | Class selection handler; FARE table column for Business Class fare |
| **Mechanism** | The Class combo box selection maps "Business Class" to the database code 'B'. The fare lookup query filters on this code to retrieve the Business Class fare amount. |
| **Dependencies** | BR-FARE-001, BR-STORE-001 |
| **Implications** | Business Class bookings represent mid-tier pricing. |

---

### BR-FARE-004: Economic Class Fare Tier

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-FARE-004 |
| **Description** | When the travel class is "Economic Class" (stored as 'E'), the base fare tier is applied from the FARE table for the given flight. |
| **Source** | Class selection handler; FARE table column for Economic Class fare |
| **Mechanism** | The Class combo box selection maps "Economic Class" to the database code 'E'. The fare lookup query filters on this code to retrieve the Economic Class fare amount. |
| **Dependencies** | BR-FARE-001, BR-STORE-001 |
| **Implications** | Economic Class is the lowest fare tier, typically the most commonly booked. |

---

## 5. Access Control Rules

### BR-ACC-001: Admin-Only Deletion of Reservation Records

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-ACC-001 |
| **Description** | Only users with administrator privileges can delete reservation records. Non-admin users who attempt to delete are shown an "Access Denied" or equivalent message and the operation is blocked. |
| **Source** | `cmdDelete_Click` event handler; user role check (e.g., `If g_UserRole <> "ADMIN" Then`) |
| **Mechanism** | 1. When the Delete button is clicked, the application checks the currently logged-in user's role. 2. If the role is not "admin" (or equivalent), a `MsgBox` is displayed indicating insufficient permissions and the subroutine exits. 3. If the user is an admin, a confirmation dialog is shown before proceeding with deletion. |
| **Dependencies** | User authentication/session module; global variable or module-level variable holding the current user's role |
| **Implications** | Prevents unauthorized data loss. Admin users bear responsibility for deletions. Audit logging of deletions is recommended but may or may not be implemented. |

---

### BR-ACC-002: Field Locking in View Mode

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-ACC-002 |
| **Description** | When the form is in view/browse mode (not in ADD or EDIT mode), all input fields are locked (read-only) to prevent accidental modification of existing records. |
| **Source** | Mode management subroutine (e.g., `SetMode` or `LockFields` procedure), called after form load and after Save/Cancel operations |
| **Mechanism** | All TextBox controls have their `.Locked` property set to `True`, and combo boxes have their `.Enabled` property set to `False`. Navigation buttons (Next, Previous, First, Last, Find) remain enabled while data-modification buttons (Save) are disabled. |
| **Dependencies** | None |
| **Implications** | Protects data integrity during browsing. Users must explicitly enter ADD or EDIT mode to modify data. |

---

### BR-ACC-003: Field Unlocking in Add/Edit Mode

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-ACC-003 |
| **Description** | When the user enters ADD or EDIT mode (via the Add or Edit button), all data-entry fields are unlocked to allow input. Certain fields (e.g., PNR, Reservation Date) may remain locked even in ADD mode because they are auto-generated. |
| **Source** | `cmdAdd_Click` / `cmdEdit_Click` event handlers; `UnlockFields` or equivalent procedure |
| **Mechanism** | TextBox `.Locked` properties are set to `False`, combo boxes `.Enabled` to `True`. Navigation buttons may be disabled during editing to prevent moving away from an unsaved record. |
| **Dependencies** | BR-ACC-002 (reverse operation) |
| **Implications** | Provides a clear separation between browsing and editing states, reducing accidental data changes. |

---

## 6. Record Navigation Rules

### BR-NAV-001: Skip Cancelled Records During Forward Navigation

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-NAV-001 |
| **Description** | When navigating forward (Next button), records with `CANC_FLAG = 'Y'` (cancelled reservations) are automatically skipped. The form advances to the next non-cancelled record. |
| **Source** | `cmdNext_Click` event handler; loop with `CANC_FLAG` check |
| **Mechanism** | After calling `rs.MoveNext`, the code enters a `Do While` loop: if the current record's `CANC_FLAG` field equals 'Y', it calls `rs.MoveNext` again. The loop continues until a non-cancelled record is found or EOF is reached. |
| **Dependencies** | `CANC_FLAG` field in RESERVATION table; active recordset |
| **Implications** | Cancelled reservations are effectively hidden from the navigation flow, presenting only active records to the user. To view cancelled records, a separate search (BR-NAV-005) may be used. |

---

### BR-NAV-002: Skip Cancelled Records During Backward Navigation

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-NAV-002 |
| **Description** | When navigating backward (Previous button), records with `CANC_FLAG = 'Y'` are automatically skipped. The form moves to the previous non-cancelled record. |
| **Source** | `cmdPrevious_Click` event handler; loop with `CANC_FLAG` check |
| **Mechanism** | After calling `rs.MovePrevious`, the code enters a `Do While` loop checking `CANC_FLAG`. Cancelled records are bypassed by successive `rs.MovePrevious` calls until an active record is found or BOF is reached. |
| **Dependencies** | `CANC_FLAG` field; active recordset |
| **Implications** | Consistent with BR-NAV-001, backward navigation also filters out cancelled records. |

---

### BR-NAV-003: Skip Cancelled Records on First Record Navigation

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-NAV-003 |
| **Description** | When navigating to the first record (First button), if the first record in the recordset is cancelled (`CANC_FLAG = 'Y'`), the form automatically advances to the first non-cancelled record. |
| **Source** | `cmdFirst_Click` event handler; post-`MoveFirst` check and forward loop |
| **Mechanism** | After `rs.MoveFirst`, the code checks `CANC_FLAG`. If 'Y', it enters a forward loop (same as BR-NAV-001) until a non-cancelled record is found. |
| **Dependencies** | `CANC_FLAG` field; active recordset |
| **Implications** | The first record presented to the user is always an active (non-cancelled) reservation. |

---

### BR-NAV-004: BOF/EOF Boundary Checks with User Notification

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-NAV-004 |
| **Description** | When navigation reaches the beginning of file (BOF) or end of file (EOF) of the recordset, the user is notified via a message box and the current record position is restored to the last valid record. |
| **Source** | `cmdNext_Click` and `cmdPrevious_Click` event handlers; EOF/BOF checks |
| **Mechanism** | 1. After `MoveNext`, if `rs.EOF = True`, display "You have reached the last record" and call `rs.MoveLast`. 2. After `MovePrevious`, if `rs.BOF = True`, display "You have reached the first record" and call `rs.MoveFirst`. 3. In both cases, the cancelled-record skipping logic (BR-NAV-001/002) respects these boundaries. |
| **Dependencies** | BR-NAV-001, BR-NAV-002 |
| **Implications** | Prevents runtime errors from navigating past recordset boundaries and provides clear user feedback about navigation limits. |

---

### BR-NAV-005: Find by PNR with Cancellation Status Reporting

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-NAV-005 |
| **Description** | The Find function searches for a reservation by PNR Number. If the located record has `CANC_FLAG = 'Y'`, the user is informed that the reservation has been cancelled. |
| **Source** | `cmdFind_Click` event handler; PNR search logic with `CANC_FLAG` check |
| **Mechanism** | 1. User enters a PNR in the search input. 2. The recordset is searched using `rs.Find` or a SQL query filtered by PNR. 3. If found and `CANC_FLAG = 'Y'`, a message box displays "This reservation has been cancelled" or equivalent. 4. If found and active, the record is displayed. 5. If not found, a "Record not found" message is shown. |
| **Dependencies** | RESERVATION table; PNR field |
| **Implications** | Unlike navigation (which silently skips cancelled records), Find explicitly reports cancellation status, allowing staff to confirm the status of specific reservations. |

---

## 7. Seat Tracking Rules

### BR-SEAT-001: Increment Seat Count on Confirmed Reservation Save

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-SEAT-001 |
| **Description** | When a reservation with "Confirmed" status is saved, the system updates the FLIGHT table to increment the number of booked seats for the selected class on the corresponding flight and date. |
| **Source** | `cmdSave_Click` event handler; post-INSERT/UPDATE logic for confirmed bookings |
| **Mechanism** | 1. After successfully saving the reservation record, the code checks the reservation status. 2. If status is "Confirmed", an UPDATE query is executed on the FLIGHT table: `UPDATE FLIGHT SET <class>_SEATS = <class>_SEATS + 1 WHERE FLIGHT_NO = '<flightno>' AND FLIGHT_DATE = '<date>'`. 3. The specific column updated depends on the class: First Class seats, Business Class seats, or Economic Class seats. |
| **Dependencies** | FLIGHT table; reservation status field; Class field (BR-STORE-001) |
| **Implications** | Maintains real-time seat availability. Overbooking prevention depends on downstream checks (not necessarily in this form). Accurate seat counts are critical for operational planning. |

---

### BR-SEAT-002: Create New Flight Record if None Exists

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-SEAT-002 |
| **Description** | If no record exists in the FLIGHT table for the given flight number and date combination at the time of a confirmed reservation save, a new record is created with an initial seat count of 1 for the selected class. |
| **Source** | `cmdSave_Click` event handler; conditional INSERT on FLIGHT table |
| **Mechanism** | 1. Before updating seat counts, the code queries the FLIGHT table for a matching flight number and date. 2. If no record is found (`rs.EOF` or `RecordCount = 0`), an INSERT statement creates a new row: `INSERT INTO FLIGHT (FLIGHT_NO, FLIGHT_DATE, <class>_SEATS) VALUES ('<flightno>', '<date>', 1)`. 3. Other class seat columns are initialized to 0. |
| **Dependencies** | BR-SEAT-001; FLIGHT table structure |
| **Implications** | Ensures the FLIGHT table always has a record for any date/flight combination with at least one booking. This is a lazy-initialization pattern -- FLIGHT records are created on demand rather than pre-populated. |

---

### BR-SEAT-003: Waiting Status Does Not Update Seat Counts

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-SEAT-003 |
| **Description** | Reservations saved with a "Waiting" (or waitlisted) status do not trigger any updates to the seat count in the FLIGHT table. |
| **Source** | `cmdSave_Click` event handler; conditional check on reservation status before seat update logic |
| **Mechanism** | The seat update logic (BR-SEAT-001 / BR-SEAT-002) is wrapped in a conditional block: `If status = "Confirmed" Then ... End If`. Waiting-status reservations bypass this block entirely. |
| **Dependencies** | BR-SEAT-001 |
| **Implications** | Waitlisted passengers do not consume physical seat allocations. When a waiting reservation is later confirmed (through a status change), the seat count update must be triggered at that point. This rule prevents overstatement of booked capacity. |

---

## 8. Data Storage and Display Rules

### BR-STORE-001: Class -- Single Character Storage with Full-Text Display

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-STORE-001 |
| **Description** | The Class of travel is stored in the database as a single character code but displayed on the form as its full descriptive text. |
| **Source** | Record load/display logic; combo box population; save logic mapping |
| **Mapping** | | Display Value | Database Code | |---|---| | First Class | F | | Business Class | B | | Economic Class | E | |
| **Mechanism** | **On Load (DB to Form):** When a record is loaded, the code reads the single-character value from the database and maps it to the full text for display in the combo box. A `Select Case` or `If-ElseIf` block handles the translation. **On Save (Form to DB):** The selected display text is reverse-mapped to the single character before inclusion in the INSERT/UPDATE SQL statement. |
| **Dependencies** | Class combo box; RESERVATION table schema |
| **Implications** | Reduces storage requirements while providing a user-friendly interface. Any changes to class categories require updates to both the mapping logic and the combo box list. |

---

### BR-STORE-002: Flight Type -- Single Character Storage with Full-Text Display

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-STORE-002 |
| **Description** | The Flight Type is stored in the database as a single character code but displayed on the form as its full descriptive text. |
| **Source** | Record load/display logic; combo box or label population |
| **Mapping** | | Display Value | Database Code | |---|---| | Domestic | D | | International | I | |
| **Mechanism** | Identical pattern to BR-STORE-001. On load, 'D' maps to "Domestic" and 'I' maps to "International". On save, the reverse mapping is applied. |
| **Dependencies** | Flight Type field; RESERVATION or FLIGHT_SCH table schema |
| **Implications** | Flight type classification affects fare structures, documentation requirements (e.g., passport needed for international), and operational routing. |

---

### BR-STORE-003: Branch Code -- Abbreviated Storage with Full Display

| Attribute | Detail |
|---|---|
| **Rule ID** | BR-STORE-003 |
| **Description** | The Branch Code is stored in the database as the first 4 characters of the branch identifier but displayed on the form with the full branch name appended. |
| **Source** | Record load/display logic; branch combo box or label population |
| **Mechanism** | **On Load:** The 4-character branch code from the database is used to look up the full branch name (either from a BRANCH lookup table or an in-memory collection). The display shows the code concatenated with the branch name (e.g., "DELH - Delhi Office"). **On Save:** Only the first 4 characters (the code portion) are extracted and stored in the database. |
| **Dependencies** | Branch lookup table or hardcoded branch list; RESERVATION table branch code field |
| **Implications** | Allows branches to have human-readable names while maintaining compact storage. New branches require updates to the lookup data source. |

---

## 9. Rule Dependency Matrix

The table below shows how rules relate to and depend on each other.

| Rule ID | Depends On | Depended On By |
|---|---|---|
| BR-VAL-001 | -- | BR-VAL-010 |
| BR-VAL-002 | -- | BR-VAL-012 |
| BR-VAL-003 | All form fields | -- |
| BR-VAL-004 | -- | BR-VAL-011 |
| BR-VAL-005 | BR-AUTO-001 | -- |
| BR-VAL-006 | -- | BR-FARE-001 |
| BR-VAL-009 | BR-FARE-001 | -- |
| BR-VAL-010 | BR-VAL-001 | -- |
| BR-VAL-011 | BR-VAL-004 | -- |
| BR-VAL-012 | BR-VAL-002 | -- |
| BR-AUTO-001 | DB connectivity | BR-VAL-005, BR-NAV-005 |
| BR-AUTO-002 | System clock | -- |
| BR-FARE-001 | FLIGHT_SCH, FARE tables | BR-FARE-002, BR-FARE-003, BR-FARE-004 |
| BR-FARE-002 | BR-FARE-001, BR-STORE-001 | -- |
| BR-FARE-003 | BR-FARE-001, BR-STORE-001 | -- |
| BR-FARE-004 | BR-FARE-001, BR-STORE-001 | -- |
| BR-ACC-001 | User auth module | -- |
| BR-ACC-002 | -- | BR-ACC-003 |
| BR-ACC-003 | BR-ACC-002 | -- |
| BR-NAV-001 | CANC_FLAG field | BR-NAV-004 |
| BR-NAV-002 | CANC_FLAG field | BR-NAV-004 |
| BR-NAV-003 | CANC_FLAG field | -- |
| BR-NAV-004 | BR-NAV-001, BR-NAV-002 | -- |
| BR-NAV-005 | PNR field, CANC_FLAG | -- |
| BR-SEAT-001 | FLIGHT table, status, class | BR-SEAT-003 |
| BR-SEAT-002 | BR-SEAT-001 | -- |
| BR-SEAT-003 | BR-SEAT-001 | -- |
| BR-STORE-001 | -- | BR-FARE-002, BR-FARE-003, BR-FARE-004, BR-SEAT-001 |
| BR-STORE-002 | -- | -- |
| BR-STORE-003 | Branch lookup | -- |

---

## Appendix -- Field Reference

### A1. Form Fields and Constraints Summary

| # | Field Name | Control Type | Max Length | Validation | Auto-Generated | Locked in View |
|---|---|---|---|---|---|---|
| 1 | PNR Number | TextBox | 5 | Numeric (auto) | Yes (BR-AUTO-001) | Yes |
| 2 | Reservation Date | TextBox/DatePicker | -- | Date format | Yes (BR-AUTO-002) | Yes |
| 3 | Flight Number | TextBox | 7 | Alphanumeric | No | Yes |
| 4 | Origin | TextBox | 7 | Alphanumeric | No | Yes |
| 5 | Destination | TextBox | 7 | Alphanumeric | No | Yes |
| 6 | Service Code | TextBox | 4 | Alphanumeric | No | Yes |
| 7 | Class | ComboBox | -- | Selection only | No | Yes |
| 8 | Flight Type | ComboBox | -- | Selection only | No | Yes |
| 9 | Ticket Fare | TextBox | 6 | Numeric | Auto-lookup (BR-FARE-001) | Yes |
| 10 | Total Fare | TextBox | 6 | Numeric | Calculated | Yes |
| 11 | Passenger Name | TextBox | 20 | Alpha + Space (BR-VAL-001) | No | Yes |
| 12 | Passenger Address | TextBox | 100 | Auto-uppercase (BR-VAL-004) | No | Yes |
| 13 | Passport Number | TextBox | 8 | Numeric only (BR-VAL-002) | No | Yes |
| 14 | Branch Code | ComboBox | 4 (stored) | Selection | No | Yes |
| 15 | Status | ComboBox | -- | Confirmed/Waiting | No | Yes |
| 16 | Cancel Flag | Hidden/Internal | 1 | Y/N | System-managed | N/A |

### A2. Database Tables Referenced

| Table | Purpose | Key Fields |
|---|---|---|
| RESERVATION | Core reservation records | PNR_NO, FLIGHT_NO, RES_DATE, CLASS, STATUS, CANC_FLAG |
| FLIGHT_SCH | Flight schedule master | FLIGHT_NO, ORIGIN, DEST, FLIGHT_TYPE |
| FARE | Fare structure per flight/class | FLIGHT_NO, FIRST_FARE, BUSINESS_FARE, ECONOMIC_FARE |
| FLIGHT | Daily flight seat tracking | FLIGHT_NO, FLIGHT_DATE, FIRST_SEATS, BUSINESS_SEATS, ECONOMIC_SEATS |
| BRANCH | Branch office lookup | BRANCH_CODE, BRANCH_NAME |

### A3. Form Operations Summary

| Button | Operation | Mode Transition | Key Rules Invoked |
|---|---|---|---|
| Add | Initiate new reservation | View -> Add | BR-AUTO-001, BR-AUTO-002, BR-ACC-003 |
| Edit | Modify existing record | View -> Edit | BR-ACC-003 |
| Save | Persist record to DB | Add/Edit -> View | BR-VAL-003, BR-SEAT-001/002/003, BR-ACC-002 |
| Delete | Remove reservation | View (admin only) | BR-ACC-001 |
| Cancel | Abort current operation | Add/Edit -> View | BR-ACC-002 |
| Next | Navigate to next record | View | BR-NAV-001, BR-NAV-004 |
| Previous | Navigate to previous record | View | BR-NAV-002, BR-NAV-004 |
| First | Navigate to first record | View | BR-NAV-003, BR-NAV-004 |
| Find | Search by PNR | View | BR-NAV-005 |

---

*End of Document*
