## Obsidian Markdown Scriptures
### Table of Contents
1. [Overview](#1-overview)
2. [Features](#2-features)
3. [Built With](#3-built-with)
4. [Contact](#4-contact)
5. [Acknowledgements](#5-acknowledgements)
### 1. Overview
This is a Python tool to convert an excel file with scriptures text into linked Markdown files that display beautifully on tools like [Obsidian](https://obsidian.md/) and makes it easy to navigate and search for a better reading experience. The final result in the Obsidian graph view looks like the image below.

<img src="ScripturesToMarkdown.png" width="420px" height="270px">

It's been successfully tested with Open Bible 14-in-1 spreedsheet available [here](https://openbible.com/spreadsheets.htm).

Usage:
```Python
python3 scripture_convert_excel_to_md.py [file_path]
```
Where the `file_path` is the path to the excel file containing the scripture's verses.

The excel file must be formatted as follows.

<img src="excel_example.png" width="420px" height="270px">

For the algorithm to work:
1. The format must be as the shown in the image above;
2. There must be at least one version. Although there's no imposed upper limit to the number of versions;

Once it has created the files, simply open the directory in which they are as an Obsidian vault and style it as you wish. The `.obsidian` directory given here is a sample styling that you may use.
### 2. Features
The technical features include:
1. Organized chapter notes that include the given versions separated in quote sections;
2. Organized book notes that include links to all their chapter notes;
3. A centralized scripture note that links to all book notes;
4. Metadata details for the notes so that other tools like [Obsidian Dataview](https://community.obsidian.md/plugins/dataview) can better search and filter information;
### 3. Built With
This project was built with Python. The third-party libraries and packages are:
1. sys (open source);
2. os (open source);
3. openpyxl (open source);
### 4. Contact
You can find contact information [here](https://rchash.github.io/rc-portfolio.github.io/).
### 5. Acknowledgements
None.