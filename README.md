NCCPSCDataGraphs.py
=====================

Reads an EXCEL survey response form and produces a single PDF report
displaying graphs and text summaries of each question indicated for analysis, organized by the "Grouping" column
from the "Question Dictionary" tab.
----------------------------------------------------------------------------------------------------------------

Input File Format
-----------------
The EXCEL file requires the following:
1. "Sheet1"               -> The raw response data (one column per question, first row is question header).
2. "Question Dictionary"  -> Maps each Sheet1 Column (in order) to a Question Type, Grouping, and Scale Label (if applicable).
                             Must be defined for each column in order for analysis to be performed.

                            Column     Question Type	Grouping	Scale Label
                            A	        ID	            None	    N/A
                            B	        ID	            None	    N/A
                            C	        Timestamp	    None	    N/A
                            D	        Scale	        Who We Are	1-Strongly Disagree | 3-Neutral | 5-Strongly Agree
                            E	        Scale	        Who We Are	1-Strongly Disagree | 3-Neutral | 5-Strongly Agree
                            F	        Scale	        Who We Are	1-Strongly Disagree | 3-Neutral | 5-Strongly Agree
                            ...

3. "Analysis Directions"  -> Maps each Question Type to the graphing method that should be used.
                             This dictionary must be included as below - script doesn't support additional analysis types.

                            Question Type	    Analysis
                            ID	                Don't analyze
                            Timestamp	        Don't analyze
                            Scale	            Histogram of 1-5 Ranks
                            Open-Ended	        Don't analyze
                            Multiple Choice	    Response Frequency Histogram
                            Top 5	            Response Frequency Histogram of Top 5 in List
                            Top 5 (Other)	    If Other Selected in Top 5, replace Other Text with this.
                            Choose 10	        Response Frequency Histogram
                            Ignore	            Ignore
                            Choose 3	        Response Frequency Histogram
                            Boolean	            Histogram
                            Zip Code	        Greater Boston Map with Frequency Shading
                            Integer	            Histogram
                            Name	            Don't analyze
                            Email	            Don't analyze
                            Reach Out	        Don't analyze

API Key Requirement
-------------------
User must generate a free-tier API key from Google Gemini (https://aistudio.google.com/api-keys) and copy 
the key in a .env file.

1) To create an API key, a Project must first be created in AI Studio, and then an API key can be generated within that project.
2) A file simply called ".env" and containing the following text should then be created in the same directory as this script:
   "GOOGLE_API_KEY=your_api_key_here"
3) Replace "your_api_key_here" with the actual key.

Summary
-------
The script matches Sheet1 columns to the Question Dictionary rows by
position (both have one column/row per question, in the precise order), then
looks up the graphing method for each Question Type, and finally renders
the graphs into a single PDF, grouped into sections that match the
"Grouping" column. Question Types that are marked "Don't analyze" are not plotted.

Every blank/empty cell is treated as "N/A". For each graph, the number of
N/A (non-) responses is printed next to the question text.

Chart pages are landscape, with up to 7 questions per page: the question
text sits in a column on the left, and a small, wide chart sits to its
right. Multi-category charts (multi-select, Top 5, zip code) have a modifiable 
plotting cap of response options so each row stays compact -- this is noted 
on the chart's axis label when it happens.

Usage
-----
    NCCPSCDataGraphs.py [input.xlsx] [output.pdf]

Both arguments are optional. If you omit either one (or both), an
interactive file-picker window will pop up so you can browse for the input
workbook and/or choose where to save the output PDF -- no need to type
paths on the command line. (Requires a desktop environment; if no display
is available, the script falls back to a plain text prompt.)