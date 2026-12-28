Excel VBA – Automated Data Consolidation & Dynamic Dashboard
Project Overview

An Excel VBA-based automation solution designed to consolidate input data, validate file structures, and generate dynamic visual dashboards through an interactive user interface.
The application includes role-based authentication, automated folder creation, schema validation, dynamic column selection, and automated chart generation.

Application Workflow & Screenshots:
Step 1: Role-Based Login
Users log in via the Company Login UserForm (Admin or user1).
<img width="755" height="455" alt="image" src="https://github.com/user-attachments/assets/30602a18-9e90-46da-b8ce-d03626eca589" />

Step 2: Automated Folder Prompt
Upon login, the macro creates the Daily consolidation folder on the Desktop and prompts the user to place raw input files inside it.
<img width="424" height="171" alt="image" src="https://github.com/user-attachments/assets/fcad7175-aa96-4b4a-8578-fb0471abe408" />
<img width="89" height="95" alt="image" src="https://github.com/user-attachments/assets/1ef2d331-2ddd-4fff-86da-c9097bceaa4c" />
<img width="322" height="64" alt="image" src="https://github.com/user-attachments/assets/c45b3490-1189-46f5-b1ed-a286294d1b6d" />

Step 3: Load Data & Dynamic Columns
Clicking Load / Reset validates the column headers across all files and dynamically generates checkboxes on the Company Dashboard for every available column.
<img width="317" height="86" alt="image" src="https://github.com/user-attachments/assets/bc61ecde-dd32-41e8-8278-fde347cb2a83" />
<img width="369" height="278" alt="image" src="https://github.com/user-attachments/assets/a5fa01e9-e805-4ead-a30b-280fce411afe" />


Step 4: Automated Dynamic Chart Generation
After selecting any two fields (e.g., Region & Total Sales), clicking Generate Chart automatically builds visual charts based on the selected combination:
<img width="172" height="65" alt="image" src="https://github.com/user-attachments/assets/7485c648-aeaa-42c4-988f-7dc93a459eb1" />
<img width="649" height="306" alt="image" src="https://github.com/user-attachments/assets/ae11ed26-282b-4e3b-8337-ccec13a5b6c1" />


1. User Authentication & Role-Based Access

The application supports two authentication roles:
• Admin
	• Full access to the application.
	• Access to all available worksheets, backend data, and administrative functionalities.
• User1
	• Restricted access (Dashboard visibility only).
	• Demo Username: user1
	• Demo Password: User@123
	• Security Lockout: Account automatically blocks after 3 consecutive failed password attempts.

2. Automated Folder Creation

• Upon successful login, the application automatically creates a folder named Daily consolidation on the user's Desktop (if it does not already exist).
• This folder acts as the centralized input directory where users drop their source Excel files for processing.

3. Input Data Validation

• Before consolidating, the macro scans and validates the column headers of all input files inside the folder.
• All input files must share an identical column structure.
• If a mismatch is detected, processing stops and an error alert is displayed to prevent corrupted data merges.

4. Dynamic Column Selection

• Once validation succeeds, all available column headers are dynamically populated as checkboxes on the dashboard/interface.
• Users can interactively select the required fields for analysis without modifying any code.

5. Automated Dynamic Chart Generation

• Based on the columns selected via the checkboxes, the application automatically aggregates the data and generates visual charts.
• Charts dynamically adapt to the selected data fields for instant reporting.

Technologies Used

• Microsoft Excel
• Excel VBA & UserForms
• ADODB / FileSystemObject (FSO)
• Worksheet Protection & Visibility Control
• Dynamic Chart & Dashboard Automation

How to Use

1. Download the .xlsm workbook from this repository.
2. Open the file in Microsoft Excel and click Enable Content (Macros).
3. Log in using the credentials listed in Section 1.
4. Place your uniform Excel source files into the newly created Daily consolidation folder on your Desktop.
5. Click Load / Refresh to validate and consolidate data, select your desired columns, and generate charts.

Project Objectives

• Automate repetitive multi-file data consolidation tasks.
• Enforce strict input data structure consistency.
• Eliminate manual data preparation and human error.
• Maintain data security through role-based access control.
• Enable flexible, self-service reporting through dynamic chart generation.

Author

Mahavir Jha
Excel VBA Developer | MIS Reporting | Data Analytics | Process Automation
