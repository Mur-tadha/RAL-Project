I started this project about a year and a half ago. To understand the project, you first need to understand my work.
This explanation is much more simplified and shorter than how it works in real life but I wrote it like
this to make it short.

I work as a flight attendant, and as a flight attendant, you have two types of schedules: 
either you have a line or you are on reserve.

If you have a line, then you know your exact schedule. For example, on December 8th, 2026, 
I will have a trip to JFK at 6:00 AM, and that is my scheduled trip.

If you are on reserve, the general idea is that you work in blocks. For example, from December 8th, 2026, 
to December 11th, 2026, you will be on call. You will stay home until the company calls you for a trip. 
The company chooses your trip based on its needs, so you cannot choose your own trip. 
The nice thing about being on reserve is that you get paid no matter what, 
whether they call you for a trip or you stay home.

One rule we have is that both line holders and reserve flight attendants can pick up reserve blocks on their days off. 
But here is the catch: if a line holder picks up a reserve block on their day off, 
they go to the bottom of the list of people who get called by the scheduling team.

For example, let's say we have this schedule:

Name	Seniority Number	Reserve or Line?
John	150	              Reserve
Maria	140	              Reserve
Mike	120	              Reserve

The scheduling team will see a list like this, but much more complex. 
The real list will include how many hours each flight attendant has worked, 
how many days they are available for, and many other things.

They will start calling from the top to the bottom, so John will get called first, then Maria, and then Mike.

The thing is, if I decide to pick up that reserve block from John, for example, 
rather than taking his spot, I will actually go to the bottom of the list because I have a line. 
Regardless of my seniority, it won't matter unless two line holders pick up reserve blocks. 
In that case, seniority matters.

So the new list will look like this:

Name	       Seniority Number	   Reserve or Line?
Maria	       140	               Reserve
Mike	       120	               Reserve
Murtadha	   200	               Line


The overall idea of this program is to answer one question: if I, as a line holder, pick up a specific reserve block, 
what are the chances of me being called for a trip?
The program will give me a number that helps me decide whether or not I should pick up that reserve block.

To calculate the chances of me being called, the program considers many things. 
For example, there is a higher chance of someone calling in sick if it is a weekend or a holiday. 
It also checks how many flight attendants have posted their trips up for grabs, 
which basically means making their trips available for another flight attendant to pick up.

The code starts by reading a PDF file and converting it into a string. 
It then takes that string and uses the re module to extract details and insert them into an Excel sheet, 
which I basically use as my database. 
The program then uses the same sheet to extract the data and calculate the chances of me being called for a trip.

Note 1:
The program will not work without the PDF file. Any flight attendant can download this file from the scheduling website 
and see all employees' information, including their availability, seniority numbers, and many other 
details for a specific day. Because the file contains private employee information, 
I cannot upload it here. Unfortunately, the program will not work without this 
specific PDF file because the code was designed to read and extract information from its exact structure.

Note 2:
Every single line in the try6.py file was written by me, without using Ai at all.
The app.py and index.html files were both started by me. I created the general structure using HTML, 
basic CSS, and the Flask module. 
I used AI only to improve the front end while keeping the entire back end exactly the same. 
The reason I used Ai was because of my limited skills in front-end development, especially CSS.

Note3:
As you can see, the program needs better comments and possibly some changes to its structure to make 
it easier to understand how each part works. I understand that in a team environment, this is a must.
The only reason it is still like this is because I am the only person using it. To fully understand 
the program, you would need to be a flight attendant who works for my airline, 
have a complete understanding of how scheduling works, and also understand Python.
A few things still need some adjustments, and there are parts that I started 
writing but never improved, simply because my current focus is more on cybersecurity.
