# Excel VBA – Automated Data Consolidation & Dynamic Dashboard

## Project Overview

An Excel VBA-based automation solution designed to consolidate input data, validate data structures, and generate dynamic visual dashboards through an interactive user interface.

The application includes role-based authentication, automated folder creation, input validation, dynamic column selection, and automated chart generation.

## 1. User Authentication & Role-Based Access

The application provides two authentication roles:

**Admin**
- Full access to the application.
- Access to all available worksheets and functionalities.

**User1**
- Restricted access.
- Dashboard visibility.

## 2. Automated Folder Creation

- After successful authentication, the application automatically creates a folder named `Daily consolidation` on the user's desktop.
- This folder serves as the input data location.
- Users place their source files in this folder for processing.

## 3. Input Data Validation

- The application validates the column structure of input files.
- All input files must contain matching column names.
- If column structures do not match, the application generates an error.
- Processing continues only when the column structures are consistent.

## 4. Dynamic Column Selection

- After successful validation, all available column names are displayed in a vertical desktop form.
- Each column name is presented with a checkbox.
- Users can select the required columns for analysis.

## 5. Automated Dynamic Chart Generation

- Users select two columns using checkbox controls.
- Based on the selected columns, the application automatically generates a chart.
- The chart updates according to the selected data fields.

## Technologies Used

- Microsoft Excel
- Excel VBA
- VBA UserForms
- Worksheet Protection & Visibility
- File System Automation
- Data Validation
- Dynamic Chart Generation

## Project Objectives

- Automate repetitive data consolidation tasks.
- Ensure consistent input data structures.
- Reduce manual data preparation.
- Provide role-based access control.
- Enable flexible data analysis through dynamic chart generation.

## Author

**Mahavir Jha**

Excel VBA Developer | MIS Reporting | Data Analytics | Process Automation
