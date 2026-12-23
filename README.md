# Tuition-Management-System-VBA-Access
Desktop Tuition Management System built with Excel VBA, MS Access (ADO/SQL), Custom Ribbon XML, Automated PDF Receipts, and Hardware-Bound Licensing.
# Tuition Management System (Excel VBA + MS Access)

A complete desktop administration and billing application built with **Microsoft Excel VBA**, **MS Access (ADO/SQL)**, and **Custom Ribbon XML**. Designed for small-to-medium tuition centers to manage tutors, students, class schedules, daily attendance, monthly fee collection, and automated PDF receipts without relying on expensive cloud subscriptions.

## Key Features
* **Relational MS Access Backend:** Normalized 7-table schema (`tblTeachers`, `tblStudents`, `tblClassrooms`, `tblEnrollments`, `tblPayments`, `tblAttendance`, `tblConfig`) with referential integrity and parameterized `ADODB.Command` queries to prevent SQL injection.
* **Custom Branded ID Generators:** Automated sequential master IDs (`S0001`, `T0001`, `C0001`) and daily transaction IDs (`TMS/YYYYMMDD/P001`, `E001`, `A001`).
* **Workbook-Scoped Custom Ribbon UI:** Embedded `customUI14.xml` providing a native application menu tab isolated strictly to this workbook.
* **Automated PDF Receipt Engine:** Populates a formatted receipt template dynamically via SQL `INNER JOIN` queries and exports print-ready PDF receipts (`ExportAsFixedFormat`) for instant sharing.
* **Hardware-Bound Licensing & Backup Tools:** Offline license validation architecture tied to the Windows drive volume serial number, paired with one-click local and external database backup utilities.

## Tech Stack
* **Frontend / UI:** Excel VBA UserForms, Custom Ribbon XML (`customUI14.xml`)
* **Database / Data Access:** Microsoft Access (`.accdb`), ActiveX Data Objects (ADODB), Parameterized SQL
* **Reporting:** Native Excel PDF Export (`ExportAsFixedFormat`)

## Repository Structure
* `/src` – Exported VBA modules (`.bas`), class modules (`.cls`), and UserForm files (`.frm` / `.frx`)
* `/screenshots` – UI previews of the custom Ribbon, UserForms, and generated PDF receipt
* `Tuition_Management_System.xlsm` – Main Excel VBA application workbook
* `GitHubTuitionDB.accdb` – Demo MS Access database (unlocked for portfolio testing)

