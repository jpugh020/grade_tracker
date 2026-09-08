# Auto CompTIA Grade Tracker

While teaching a CompTIA certification class, I ran into the issue of tracking my grades and performance over the period of the class. I was initally entering data manually and conditionally formatting the excel file, but that quickly became very cumbersome since I'm not as good at comparing numbers as the computer is. 

## Features

- This app uses the C# library `ClosedXML` in order to edit .xlsx files without having to open the graphical portion of excel. I opted to use this because I also work on this project on my linux machine, and the `Microsoft.Interop.Excel` library doesn't work on any machines other than Windows. 

- Conditional Formatting: While not in the sense of what excel currently offers, this program will conditionally format the cells that it touches to allow for easier visual processing by people. If a student is passing or "mastering" a topic or test, the cells turn green and say "Yes". If they are failing or below mastery, the cell will be red and say "No". If they have yet to begin or complete the assignment, the cell will be yellow and say "Not Completed" 


# Csharp-Grade-Tracker
