- I want to build an Excel template for a business

- For chicken and co restaurant -> Think of it as Los Pollos Hermanos
- lol

- For the header, i used Chicken 'n' More
- i also used merge center to center it
- i increased the font, added fill color

    HOW TO ?
Click into cell A1
Type: Chicken 'n' More
Select A1:Z1
Home tab → Merge & Center (the button with the "a" and arrows)

- Font type is calibri, made it bold across the row and column header
- have a look at the prototype.xlsx file
- the new working file is now 'prototype_1'

- i also converted the template into a table
- i highlighted the concerned cells and click on the insert tab
- then i selected tables

- For the column headers, eg, meat pie, doughnut and all
- i made all the headers read-only, they can't be edited

    HOW TO ?
Click the Select All button (the little triangle in the top-left corner of the sheet, above Row 1 and left of Column A). This selects every cell on the sheet.

- Right-click anywhere → Format Cells → Protection tab.
- UNCHECK the box that says "Locked". Click OK. (We do this because we want to lock ONLY specific cells, not the whole sheet).
- Now, select just Row 1 (your Table headers).
- Right-click → Format Cells → Protection tab.
- CHECK the box that says "Locked". Click OK.
- Go to the Review tab on the ribbon → Click Protect Sheet.
- In the pop-up box, make sure "Select locked cells" is checked, and "Select - unlocked cells" is also checked. Enter a password (e.g., 123) if you want, or leave it blank to just lock it without a password. Click OK.

- i locked the total, total revenue and closing stock cells, i added a password
- for protecting the sheet
- Ok,i actually unlocked all
- for now, lets focus on building the workflow, when we're done,
- we can now protect
- i have built the working logic in sheet_one (call it Day One)
- so for Day Two, in its opening stock, we bring it the closong stock of day one

- i also used named ranges, selected day one's B6-L6 and called it day_one_closing, we only use this named range for now at least

- so in the day two sheet, in the first opening_stock cell
- i just type "=day_one_closing" and hit enter

- Currently at Day Five sheet, earlier, we agreed to turn the closing stock
of previous day to named ranges and import it into the open stock of the next day

- i don't think that flies anymore
- i imported it manually now, '=Day Four'!B6 
- did this for the rest, 

- i am already at day seven, done the analysis of day seven already , revenue, sold and all

- Final Sheet, Analysis sheet
- i used a single formula to pull the revenue of each day, from day one - seven

- =INDIRECT("'Day " & CHOOSE(ROW(A3)-1, "One", "Two", "Three", "Four", "Five", "Six", "Seven") & "'!B9")
- since all the revenue are recorded in cell B9 on each sheet

- next, i moved on to the product analysis, still on the same Analysis sheet
- to look at how each product performed over the week

- take a look at the analysis sheet
- next, i'll add the price of each prod, and make a chart out of it

- in the product analysis section, i used formula to extract amount
of each sold in every day, for the last 7 days

- meat pie, chicken pie, etc
then i summed it up
- i then created 2 charts, i looking at strong market fit
other looking at cash cows (premium products)
- though sold in little quantities compared to strong market fit products, eg
- doughnuts, which are cheap but sold high, due to high demand
- cash cows still contribute immensely to the overall week revenue
- eg L & Z yoghurt

- i have locked all the cells in each day in which i performed some calc or
- used formulas, for extraction

password, X password for chats