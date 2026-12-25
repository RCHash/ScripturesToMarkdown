## Obsidian Markdown Scriptures
### Table of Contents
1. [The Problem]()
2. [Discovery]()
3. [Exploration]()
4. [The Solution](#4-the-solution)
    1. [Overview](#41-overview)
    2. [Features](#42-features)
    3. [Built With](#43-built-with)
5. [Contact](#5-contact)
6. [Acknowledgements](#6-acknowledgements)
### 1. The Problem
If you've ever read the scriptures on paper, you've noticed that, due to its large size, it's not an easy task to manipulate it. Also, finding specific terms or phrases is a very difficult task if it's on paper (considering you're not fairly familiar with the text itself; otherwise, it may be just difficult).

Also, younger people are more easily drawn to more visually appealing formats for reading content, including the scriptures. But paper versions of the scriptures that are visually appealing tend to be much more expensive.

There's also the potential damage that can be done to the scriptures on paper due to its physical nature (e.g., spilling water on it), which may be a sin itself depending on which scriptures we're dealing with, but may also damage the readability of the text contained therein, which is also undesirable (especially if it's a sin or the paper version of the scriptures is expensive).

Furthermore, if you're the kind of person who likes to take notes on the scriptures (either directly on them - which I don't recommend - or on a physical notebook), you may have noticed that going back to your notes and finding something in them is a hard task, as you'll probably have to flip through a lot of pages to find what you want.
### 2. Discovery
There are plainly obvious options to physical scriptures, such as digital versions made available on websites online or apps. But they're usually not visually appealing and are hard to navigate. Also, most of them don't allow you to take notes and are limited to one or a few versions of the scriptures.

You could also think of finding (or making) a version of the scriptures on a different medium (e.g., on stone), but that would likely be very expesive and wouldn't really address the issues presented in the problem statement (maybe except for the potential damage caused by, say, spilling water on it).
### 3. Exploration
Thus, we're reduced to few options:
1. Finding a suitable digital version of the scriptures that allow you to take notes;
2. Making your own visually appealing digital version of the scriptures that allow you to take notes;

As it turns out, finding a suitable digital version of the scriptures that allow you to take notes may be challenging, depending on which scriptures we're talking about, especially one that is widely available. Websites are not widely available simply because they require an intenet connection. Apps, on the other hand, are better at that **if** they store the scriptures database locally.

But again, depending on the scriptures we're talking about, finding such an app could be a hard task. Also, if you want your notes to be widely accessible on devices other than your cellphone, apps may not be the best option as there may be simply no desktop versions of them, or their data is simply not easily shared across devices, which heavily limits your access to your notes.

On the other hand, making your own visually appealing digital version of the scriptures that allow you to take notes is no easy task either, unless you're an experienced programmer, or a creative problem solver, with plenty of time to spare on this task.

As it turns out, there is at least one possible solution to this problem that is visually appealing, allows you to take notes, comprises various versions of the scriptures, makes them easily searchable, and can be made available across many devices while making your notes portable.

The idea is to use [Obsidian](https://obsidian.md/) to make the scriptures easy to navigate, to allow you to take notes, and make both easily searchable. In order to make it available and synchronized across devices, you can use some kind of auto-sync cloud storage service (such as Google Drive) as your Obsidian vault and connect those devices to the cloud storage service.

The only missing pieces would be organizing the scriptures in markdown notes and make them visually appealing.
### 4. The Solution
If you do some research, you can find online versions of scriptures made available in excel format (or you may use your own). These are not automatically transferrable to markdown. Thus, the solution is to make a tool to convert scriptures in the excel format to markdown format.

Luckily, Obsidian already provides a graph view which makes the scriptures already visually appealing (the one in the example below looks like a plant with many flowers). But to make it further visually appealing, you can tweak the Obsidian themes to your liking. And for your convenience, a suggested theme is made available here as well.
#### 4.1. Overview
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
#### 4.2. Features
The technical features include:
1. Organized chapter notes that include the given versions separated in quote sections;
2. Organized book notes that include links to all their chapter notes;
3. A centralized scripture note that links to all book notes;
4. Metadata details for the notes so that other tools like [Obsidian Dataview](https://community.obsidian.md/plugins/dataview) can better search and filter information;
#### 4.3. Built With
This project was built with Python. The third-party libraries and packages are:
1. sys (open source);
2. os (open source);
3. openpyxl (open source);
### 5. Contact
You can find contact information [here](https://rchash.github.io/rc-portfolio.github.io/).
### 6. Acknowledgements
None.