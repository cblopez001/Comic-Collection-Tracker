# Comic Collection Tracker

### Version 1.0

An Excel-based comic book collection tracker designed to make cataloging, organizing, and managing a comic collection simple and efficient.

The project is being developed as a practical Excel workbook that combines structured data management, data validation, user-friendly data entry, and VBA automation.



### Current Version

Version: 1.0
Status: In Development

Version 1 establishes the foundation of the collection tracker, including the main collection database, standardized dropdown fields, series organization, automated Copy IDs, and a dedicated Book Entry form.



## Features

### Collection Database

The COLLECTION worksheet contains the main collection table.

Current fields include:

Copy ID
Title
Series
Issue #
Publisher
Release Year
Variant
Cover Artist
Writer
Signed
Condition
CGC/Graded
Grade
Cover Price
Purchase Price
Estimated Value
Purchase Date
Storage Location
Notes

**Automated Copy IDs**

Each book in the collection receives an automatically generated Copy ID.

The Copy ID automation provides each individual copy with a unique identifier, making it easier to distinguish between multiple copies of the same issue.

This allows the collection to track individual physical copies rather than treating identical issues as a single item.

**Standardized Dropdowns**

Dropdown menus are used for fields where consistent entries are important.

The current Condition options include:

M — Mint
NM — Near Mint
VF — Very Fine
F — Fine
VG — Very Good
G — Good
FR — Fair
PR — Poor
Publisher and other dropdown fields can be expanded as the project develops.

**Book Entry Form**

The BOOK ENTRY worksheet provides a dedicated form for adding new books to the collection.

Instead of manually scrolling to the bottom of the collection table, a user can enter the information for a book and submit it through the form.

The form currently captures:

Title
Series
Issue #
Publisher
Release Year
Variant
Cover Artist
Writer
Signed
Condition
CGC/Graded
Grade
Cover Price
Purchase Price
Estimated Value
Purchase Date
Storage Location
Notes
Book Entry VBA Automation

The Book Entry form uses VBA to automate the process of adding a new book.

When the Add Book button is used, the automation:

Reads the information entered into the BOOK ENTRY form.
Adds the information as a new row in the CollectionTable.
Places each field into its corresponding collection column.
Leaves the automated Copy ID field intact.
Clears the Book Entry form after the book is successfully added.
Returns the user to the first entry field.
Displays a confirmation message.
This creates a simple:

Book Entry → Add Book → Collection

workflow.



Workbook Structure



Worksheet

Purpose

COLLECTION

Main collection database

SERIES

Series reference and organization

BOOK ENTRY

Form used to add new books



## Automation

Version 1 currently includes two VBA automations.

1. Copy ID Automation

Automatically generates a unique Copy ID for individual books added to the collection.

2. Add Book Automation

Transfers information from the BOOK ENTRY form into the CollectionTable, then clears the form after a successful submission.

Together, these automations reduce repetitive data entry and help maintain consistency throughout the collection.



## Setup & Macro Security

This project uses VBA automation and therefore requires the macro-enabled Excel workbook (.xlsm) to be opened in Microsoft Excel Desktop.

Downloading the Workbook

After downloading the .xlsm file from GitHub, Windows may block VBA macros because the file originated from the internet.

If Excel displays a message stating that macros have been disabled:

Close the workbook.
Locate the downloaded .xlsm file in Windows File Explorer.
Right-click the file and select Properties.
On the General tab, look for the Security section.
If an Unblock checkbox is available, select it.
Click Apply, then OK.
Reopen the workbook in Microsoft Excel Desktop.
Select Enable Editing if prompted.
Select Enable Content if prompted to allow the workbook’s VBA functionality to run.
If the Unblock Option Is Not Available

Excel can also be configured to trust a specific local folder.

In Excel, go to:

File → Options → Trust Center → Trust Center Settings → Trusted Locations

Add the folder containing the workbook as a trusted location, then close and reopen the workbook.

## Security Note

Only enable macros for workbooks from a source you trust.

This project requires VBA because automation is used for features such as automatic Copy ID generation and the Book Entry submission workflow.



## Project Goals

The long-term goal is to develop the workbook into a complete collection-management system while keeping it easy to use.

Planned improvements may include:

Improved Series management
Additional automated fields
Collection statistics
Estimated collection value calculations
Search and filtering tools
Collection dashboards
Improved duplicate/copy tracking
Additional data validation
Improved user interface
Documentation and setup instructions


Version History

Version 1.0

Initial development version.

Created the main collection database
Added Series organization
Added standardized dropdown menus
Added automated Copy ID generation
Created the Book Entry form
Added the Add Book VBA automation
Added automatic Book Entry form clearing
Established the foundation for future collection-management features


## Screenshots

Screenshots demonstrating the workbook and its features will be added as the project develops.

Suggested screenshots:

Main Collection table
Book Entry form
Series sheet
Condition dropdown
Add Book workflow
Automated Copy ID
Example of the completed collection record


## Requirements

Microsoft Excel
Microsoft Excel Desktop recommended
Macro-enabled Excel workbook (.xlsm)
VBA/macros enabled for automated functionality


## Development

This project is being developed incrementally. Features are tested and documented as they are added.

The workbook is currently intended as a practical collection-management tool and a foundation for future development.

The project is being maintained using Git and GitHub to track development progress and version history.



## License

License information will be added when the project is ready for public release.
