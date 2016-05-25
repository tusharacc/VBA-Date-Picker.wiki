Welcome to the VBA-Date-Picker wiki!

Excel 2003 had a feature “Date Time Picker”. Date time picker was a GUI way of selecting a date in excel, but from Excel-2007 onwards for some weird reason the feature was removed.

In excel 2007, date time picker can be installed by copying mscomct2.ocx from microsoft’s site and registering it, but what if the excel will be used in different system that has the file missing?

For one of the tool that I was developing, I faced the same question and decided to create a user form to select a date. This post is about how to use and customize the code to suit the need of individual developers.

1. Below is the look and feel of the Calendar.xlsm. Row 2, Column 2 of the excel will show the date selected by user. Calendar will be loaded by clicking the command button “Show Calendar”
(Check screenshot-1)

![Screenshot 1](https://github.com/tusharacc/VBA-Date-Picker/blob/master/Screenshot%20-%201.png)

2. The user form frmCalendar is made of -
A. 42 commands button that will display date.
B. A command button “Close” to close the user form.
C. Combo Box “Month” to select desired month
D. Combo Box “Year” to select desired year.
(Check Screenshot2)

![](https://github.com/tusharacc/VBA-Date-Picker/blob/master/screenshot%20-%202.png)

3. The calendar, by default, will show the dates of current month, but developer can change it. Below is the code that displays calendar.
Dim c As clsCalendar
Set c = New clsCalendar
cl.ShowForm = True
c.init year(Now()) - 1, year(Now()) + 1
c.ShowForm year(Now()), Month(Now())
DateSelectedByUser = cl.DateSelected & " " & cl.MonthSelected & " " & cl.YearSelected

Entire calendar is coded in class clsCalendar. The class has following methods -
init – This method initializes the clsCalendar, basically plays the role of constructor. The input to this method is the range of year that developer wants to show on the user form.
ShowForm – The method takes the month and year for which the dates will be displayed.The method has logic to
A. Calculate the number of days(leap year is accounted for)
B. Decide the last date of month 29,30 or 31.
C. Calculate the first day for the first date of month
D. Assign date to correct command button on user form frmCalendar

Apart from the above way, I used another way to display calendar. In this, I used excel cells to display the dates and user can select the date by clicking on a date. Clicking will make the cell red.If user wants to deselect the date, he or she can select again and cell will no longer be red. The said calendar requires -
1. A Combobox for selecting Month and
2. A Combobox for selecting year.

Below is the look and feel of Calendar
(Check screenshot-3)

![](https://github.com/tusharacc/VBA-Date-Picker/blob/master/screenshot%20-%203.png)

Designing Calendar this way requires muliple event handling. The first one is Workbook_open, because the combo box for year and month needs to be filled before user uses it. Use ADDITEM method of combobox object to add months to the combobox.
Second event is to handle when user selects a month or year. This even will use clsCalendar to get all the date information and then will show the dates on worksheet. The event will mandates user to pass the location of the first cell that can have a date.
Finally handling worksheet change event to select/deselect date.
First create the array to hold location,where the calendar resides. Two arrays one for rows and another for columns will be created. If the user has selected a cell which lies on calendar area, then check if the cell is red, if it is, then make it white otherwise make it red.

With this, I come to end of my post. Hope the code is reusable. For any feedback or question, please feel free to drop a mail.