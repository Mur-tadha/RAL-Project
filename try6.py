import PyPDF2
from openpyxl.styles import Font
from openpyxl import workbook, load_workbook
import re
from datetime import datetime, date, timedelta, time
from zoneinfo import ZoneInfo
import os

##########################################################################################################################################################################
# Web hooks (added)
uploaded_filename = None

def set_uploaded_filename(filename):
    """Called by app.py after the user uploads a PDF."""
    global uploaded_filename
    uploaded_filename = filename
##########################################################################################################################################################################

class UserInput:
    def __init__(self):
        self.percentage = 0
        self.open_time_trips = 0
        self.grab_trips = 0
        self.AM_PM_ER = ""
        self.ps_num = 0
        self.block_length = 0
        self.base = ""
        self.my_senioriy = 0
        self.fa_seniority  = ""

    def user_input(self, open_time_trips, grab_trips, AM_PM_ER, block_lenght, seniority, fa_sen):
        self.open_time_trips = open_time_trips
        self.grab_trips = grab_trips
        self.AM_PM_ER = AM_PM_ER
        self.block_length = block_lenght
        self.my_senioriy = seniority
        self.fa_seniority  = fa_sen

    def extract_text_from_pdf(self, filename):
        """Extract text from uploaded PDF file."""
        path = os.path.join("uploads", filename)
        if not os.path.exists(path):
            return "File not found"

        text = ""
        with open(path, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            for page in reader.pages:
                page_text = page.extract_text() or ""
                text += page_text
        return text

    def base_timezone(self, base):  #find what base and get the correct time for it
        if base == "ANC":
            "America/Anchorage"
        else:
            self.base = "America/Los_Angeles"
        return self.base

# Global instance for your pipeline (so app.py can set real values)
u = UserInput()

def set_user_input(open_time_trips, grab_trips, AM_PM_ER, block_length, seniority, fa_sen):
    """
    Called by app.py with the REAL values from the web form.
    This does not change your logic; it just fills the existing 'u'.
    """
    u.user_input(open_time_trips, grab_trips, AM_PM_ER, block_length, seniority, fa_sen)
    return u

##########################################################################################################################################################################

class PdfExtractor:
    def __init__(self):
        self.am = []
        self.pm = []
        self.er = []

    @staticmethod
    def extract_text_from_pdf(path):
        try:
            text = ""
            with open(path, "rb") as f:
                reader = PyPDF2.PdfReader(f)
                for page in reader.pages:
                    page_text = page.extract_text() or ""
                    text += page_text + "\n"
            if text.strip():
                return text
        except Exception:
            pass

    @staticmethod
    def collect_am_pm_er_strings(raw_text):
        """
          detect section headers like:
          SEA - AM/AU, SEA-AM/AU, AM/AU
          SEA - PM/PU, SEA-PM/PU, PM/PU
          SEA - ER/EU, SEA-ER/EU, ER/EU
        Then we take the text from each header up to the next header
        and glue all AM chunks together, all PM chunks together, all ER chunks together.
        """

        header_re = re.compile(
            r"""
            (?:
              [A-Z]{3}        # optional base like SEA
              \s*[-–—]?\s*    # optional dash
            )?
            (
              A\s*M\s*/\s*A\s*U |   # AM/AU (allow spaces)
              P\s*M\s*/\s*P\s*U |   # PM/PU
              E\s*R\s*/\s*E\s*U     # ER/EU
            )
            """,
            re.IGNORECASE | re.VERBOSE,
        )

        markers = []
        for m in header_re.finditer(raw_text):
            label = m.group(1).upper().replace(" ", "")
            if "AM/AU" in label:
                kind = "AM"
            elif "PM/PU" in label:
                kind = "PM"
            elif "ER/EU" in label:
                kind = "ER"
            else:
                continue
            markers.append((m.start(), kind))

        if not markers:
            # no headers found; return empty strings
            return {"AM": "", "PM": "", "ER": ""}

        markers.sort(key=lambda x: x[0])
        N = len(raw_text)

        chunks = {"AM": [], "PM": [], "ER": []}
        for i, (pos, kind) in enumerate(markers):
            start = pos
            end = markers[i + 1][0] if i + 1 < len(markers) else N
            chunks[kind].append(raw_text[start:end])

        return {
            "AM": " ".join(chunks["AM"]).strip(),
            "PM": " ".join(chunks["PM"]).strip(),
            "ER": " ".join(chunks["ER"]).strip(),
        }


    def run(self):

        text = self.extract_text_from_pdf(uploaded_filename)
        sections = self.collect_am_pm_er_strings(text)

        self.am = sections["AM"]
        self.pm = sections["PM"]
        self.er = sections["ER"]

##########################################################################################################################################################################

class Re:
    def __init__(self):
        super().__init__()
        self.day = ""
        self.month = ""
        self.time = ""

    def unreadable_list(self, section):
        temp_list = []
        pattern = re.compile(r'\d{2,3}:\d{3,5}.\d{1,5}Y{0,5}\d{6,10}\*{0,1}')
        matches = pattern.finditer(section)
        for i in matches:
            temp_list.append(list(i.group()))
        return temp_list

    def date(self):
        pattern = re.compile(r'\d{1,2}[A-Z][a-z]{2}202\d')
        for m in pattern.finditer(pdf_text):

            return m.group()  # returns on first match (stops here)

##########################################################################################################################################################################

class Excel():
    def __init__(self):
        self.book = load_workbook("excel_file.xlsx")
        self.sheet = self.book.active
        self.book.remove(self.book.active)

        self.book.create_sheet("RAL")
        self.sheet = self.book.active

        self.number = {
                        **{f"am{i+1}": 0 for i in range(6)},
                        **{f"pm{i+1}": 0 for i in range(6)},
                        **{f"er{i+1}": 0 for i in range(6)}
        }

        self.last_on_list = ""
        self.first_on_list = ""
        self.position = ""

    def appedning(self, temp_unreadable, range_begining, start, section):
        for i in range(range_begining, len(temp_unreadable)):
            temp = -1
            PS_num = ""
            seniority_num = temp_unreadable[i][temp_unreadable[i].index(".")+2:-7]


            for x in seniority_num:
                try:
                    seniority_num.remove("Y")
                except ValueError:
                    continue


            if len(seniority_num) == 5:
                seniority_num= seniority_num[:-1]


            self.sheet[f"A{i+start}"].value = int(temp_unreadable[i][0])

            self.sheet[f"{section}{i+start}"].value = "X"

            if temp_unreadable[i][-1] == "*":
                for x in range(8):
                    PS_num += temp_unreadable[i][temp]
                    temp -= 1
            else:
                for x in range(7):
                    PS_num += temp_unreadable[i][temp]
                    temp -= 1

            self.sheet[f"F{i+start}"].value = PS_num[::-1]
            self.sheet[f"E{i+start}"].value = "".join(seniority_num)

    def write(self):
        self.appedning(am_unreadable_list, 0, 2, "B")
        self.sheet.insert_rows(2+len(am_unreadable_list))
        self.appedning(pm_unreadable_list, 0, 3+len(am_unreadable_list), "C")
        self.sheet.insert_rows(3+len(pm_unreadable_list)+len(am_unreadable_list))
        self.appedning(er_unreadable_list, 0, 4+len(pm_unreadable_list)+len(am_unreadable_list), "D")
        self.book.save("excel_file.xlsx")

    def count_days(self, cell, cell2, r, x, key):
        if self.sheet[f"{cell}{r}"].value == x and self.sheet[f"{cell2}{r}"].value == "X":
            self.number[key] += 1
    # if self.sheet[f"A1"].value == 1 and self.sheet[f"B1"].value == "X":
    # if self.sheet[f"A1"].value == 2 and self.sheet[f"B1"].value == "X":
    def read(self):
        r = 1
        while r < 3000:
            for x in range(1, 7):
                self.count_days("A", "B", r, x, f"am{x}")
            for x in range(1, 7):
                self.count_days("A", "C", r, x, f"pm{x}")
            for x in range(1, 7):
                self.count_days("A", "D", r, x, f"er{x}")
            r += 1
        return self.number

    def first_fa_on_list(self, block_length, cell):
        if cell == "AM":
            cell = "B"
        elif cell == "PM":
            cell = "C"
        else:
            cell = "D"

        for i in range(1, 3000):
            if self.sheet[f"A{i}"].value == block_length and self.sheet[f"{cell}{i}"].value == "X":
                self.first_on_list = self.sheet[f"A{i}"]
                break
        self.first_on_list = int(self.first_on_list.coordinate[1:])
        return self.first_on_list

    def last_fa_on_list(self, block_length, cell):
        if cell == "AM":
            cell = "B"
        elif cell == "PM":
            cell = "C"
        else:
            cell = "D"
             # This will find out the last person of the specific block for example the last on 2 day AM
        for i in range(1, 3000):
            if self.sheet[f"A{i}"].value == block_length and self.sheet[f"{cell}{i}"].value == "X":
                self.last_on_list = self.sheet[f"A{i}"]

        self.last_on_list = int(self.last_on_list.coordinate[1:])
        return self.last_on_list

    def where_i_fit(self, seniority):



        starting_cell = self.last_on_list
        ending_cell = self.first_on_list
        loop = starting_cell - ending_cell

        i = 0
        while i < loop:
            fa_seniority = self.sheet[f"E{starting_cell}"].value

            if int(fa_seniority) > int(seniority):
                self.position = starting_cell
                return self.position
            starting_cell = starting_cell - 1
            i += 1

    def is_the_fa_in_list(self, num):
        for i in range(1, 3000):
            if self.sheet[f"E{i}"].value == num:
                self.sheet[f"E{i}"].coordinate

    def find_my_ps(self, number):

        wb = load_workbook("excel_file.xlsx", data_only=True)
        ws = wb.active

        target = str(number).strip()          # user never enters '*'

        # 1) locate the row that contains the number (cell may include '*' on edges)
        found_row = None
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                if cell.value is None:
                    continue
                text = str(cell.value).strip()
                if text.strip('*') == target:  # ignore leading/trailing '*'
                    found_row = cell.row
                    break
            if found_row:
                break
        if not found_row:
            wb.close()
            return None
        return found_row

    def count_above(self, number):                #////////////// need the PS# or Seniorty number from the user

        wb = load_workbook("excel_file.xlsx", data_only=True)
        ws = wb.active

        target = str(number).strip()          # user never enters '*'

        # 1) locate the row that contains the number (cell may include '*' on edges)
        found_row = None
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                if cell.value is None:
                    continue
                text = str(cell.value).strip()
                if text.strip('*') == target:  # ignore leading/trailing '*'
                    found_row = cell.row
                    break
            if found_row:
                break
        if not found_row:
            wb.close()
            return {}

        # 2) which column has 'X' on that row? (B, C, or D)
        x_col = None
        for col in ("B", "C", "D"):
            v = ws[f"{col}{found_row}"].value
            if isinstance(v, str) and v.strip().upper() == "X":
                x_col = col
                break
        if x_col is None:
            wb.close()
            return {}

        # helper: parse A cells to int, also tolerate stray '*' in cells
        def to_int(v):
            try:
                return int(str(v).strip().strip('*'))
            except Exception:
                return None

        # 3) A on the found row = k
        k = to_int(ws[f"A{found_row}"].value)
        if k is None or k < 1:
            wb.close()
            return {}

        # 4) count all rows ABOVE with same X column, grouped by A==1..k
        counts = {i: 0 for i in range(1, k + 1)}
        r = found_row - 1
        while r >= 1:
            a_up = to_int(ws[f"A{r}"].value)
            x_up = ws[f"{x_col}{r}"].value
            if isinstance(x_up, str) and x_up.strip().upper() == "X" and a_up in counts:
                counts[a_up] += 1
            r -= 1

        wb.close()
        return counts

    # In case the FA didn't pick up the trip yet, then this will find out where I fit in the list and then see if that person Who
    # I picked up the trip from is lower than me or higher this will change how many people above me based on that
    def correcrt_above(self, fa_position, my_position):
        for i in range(1, 300):
            if self.sheet[f"E{i}"].value == str(fa_position):
                fa_position = int(self.sheet[f"E{i}"].coordinate[1:])
                break

        if my_position >= fa_position:
            return 0
        else:
            return 1


    def find_my_seniority(self, num):
        return self.sheet[f"E{num}"].value


##########################################################################################################################################################################

class Time:
    def __init__(self):
        global re_obj
        self.now = datetime.now(ZoneInfo(u.base))

        self.year = self.now.year
        self.month = self.now.month
        self.day = self.now.day
        self.hour = self.now.hour
        self.minute = self.now.minute

        self.month_num = 0

        self.day_in_RAL =  0
        self.month_in_RAL = 0
        self.year_in_RAL = 0

        self.days_until_trip = 0                        #save how many days until the blcok
        self.score = 0

    def day1(self):
        pattern = re.compile(r'\d{1,2}')
        for m in pattern.finditer(re_obj.date()):
            return int(m.group())

    def month1(self):
        pattern = re.compile(r'[A-Z][a-z][a-z]')
        for m in pattern.finditer(re_obj.date()):
            return m.group()

    def year1(self):
        pattern = re.compile(r'\d{4}')
        for m in pattern.finditer(re_obj.date()):
            return int(m.group())

    def month_to_number(self, month):
        self.month_num = {
            "Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4,
            "May": 5, "Jun": 6, "Jul": 7, "Aug": 8,
            "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12
        }
        return self.month_num.get(month)

    def holiday(self, days_long, month, day, year):  # base example is:   "America/Los_Angeles"

        start_time = datetime(year, month, day, tzinfo=ZoneInfo(u.base))


        fixed_holidays = [
            (1, 1),   # New Year's Day
            (7, 4),   # Independence Day
            (10, 31), # Halloween
            (12, 24), # Christmas Eve
            (12, 25), # Christmas Day
        ]

        # Thanksgiving (4th Thursday of November)
        def thanks_giving(year) -> datetime:
            d = datetime(year, 11, 1, tzinfo=start_time.tzinfo)
            while d.weekday() != 3:  # find first Thursday
                d += timedelta(days=1)
            return d + timedelta(weeks=3)  # 4th Thursday

        self.score = 0

        for i in range(days_long):
            day = start_time + timedelta(days=i)

            # Check holidays
            if (day.month, day.day) in fixed_holidays:
                self.score += 3
            if day.date() == thanks_giving(day.year).date():
                self.score += 3

            # Check weekends
            if day.weekday() == 5:  # Saturday
                self.score += 3
            elif day.weekday() == 6:  # Sunday
                self.score += 2

        return self.score

    def main(self, trip_type):
        self.day_in_RAL =  self.day1()
        self.month_in_RAL = self.month_to_number(self.month1())
        self.year_in_RAL = self.year1()

        now = datetime.now(ZoneInfo(u.base))

        # Decide trip start time
        if trip_type in ["AM", "ER"]:
            trip_time = time(0, 0)   # 12:00 AM
        elif trip_type == "PM":
            trip_time = time(10, 0)  # 10:00 AM

        # Build full trip datetime
        trip_datetime = datetime(self.year_in_RAL, self.month_in_RAL, self.day_in_RAL,
                                trip_time.hour, trip_time.minute,
                                tzinfo=ZoneInfo(u.base))

        # Calculate minutes difference
        delta = trip_datetime - now
        self.days_until_trip = int(delta.total_seconds() // 60)
        return self.days_until_trip

##########################################################################################################################################################################

# Notes fix the time and ask for a base, if it's ANC, the whole timeline will change

################################# THIS PART FOR FLASK_APP #########################################################

def run_all():
    global am_unreadable_list, pm_unreadable_list, er_unreadable_list, pdf_text, run, am1, u, re_obj
    # use the existing global `u` populated by app.py; don't overwrite it
    # u = UserInput()  # ← (kept out so your real inputs from app.py remain)

    # This will extract the text from the PDF file and store it in variables
    pdf = PdfExtractor()
    pdf.run()
    am_section = pdf.am
    pm_section = pdf.pm
    er_section = pdf.er

    pdf_text = pdf.extract_text_from_pdf(uploaded_filename)

    # This will run the Re module and save each FA info from the RAL in a list
    re_obj = Re()
    if am_section:
        am_unreadable_list = re_obj.unreadable_list(section=am_section)
    if pm_section:
        pm_unreadable_list = re_obj.unreadable_list(section=pm_section)
    if er_section:
        er_unreadable_list = re_obj.unreadable_list(section=er_section)

    # This will read write the info into excel sheet and also read info form the excel sheet
    excle_obj = Excel()
    run = excle_obj.write()
    am1 = excle_obj.read()

    # This will take the time info from RAL and also find out if the day fall into a holiday or weekend.
    base = am_section[:3]      # Find out what base I am the first 3 letters in am_section
    u.base = u.base_timezone(base)

    t = Time()
    days_until_trip =  t.main(u.AM_PM_ER)            #this will return how many days until the blcok percentage

    # need to run this because it will return a needed a variable
    # this will give me the last person on the list of let's say 2 day AM block
    excle_obj.first_fa_on_list(u.block_length, u.AM_PM_ER)
    excle_obj.last_fa_on_list(u.block_length, u.AM_PM_ER)

    open_times_trips = u.open_time_trips
    grab_trips = u.grab_trips
    AM_PM_ER = u.AM_PM_ER

    my_seniorty = excle_obj.find_my_ps(u.my_senioriy)      # run this function to know if  my seniority in the list will give either cell address 237 or None

    if my_seniorty:
        total_people_above_me = excle_obj.count_above(u.my_senioriy)
        print(total_people_above_me)
    else:
        where_i_fit = excle_obj.where_i_fit(u.my_senioriy)    # run this function to get where I will fit in the list based on my list 237
        where_i_fit += excle_obj.correcrt_above(u.fa_seniority , where_i_fit) # edit where i fit based on the fa who I will pick up the trip from
        count_above_seniority = int(excle_obj.find_my_seniority(where_i_fit)) # run this to find the actuall seniority number
        total_people_above_me = excle_obj.count_above(count_above_seniority) # use that seniority number to count aboove

    people_above_me = list(total_people_above_me.items())[-1][1]
    if people_above_me == 0:
        people_above_me = 1
    if open_times_trips == 0:
        open_times_trips = 1

    open_time_percent = (open_times_trips / people_above_me) * 31      #open time perceantge (it's wrong fix it and make sure it takes divided by zero)
    if open_time_percent > 31:
        open_time_percent = 31

    if people_above_me == 1:
        people_above_me = 2
    if grab_trips == 0:
        grab_trips = 1

    grab_percent = (grab_trips / people_above_me) * 15

    if grab_percent > 15:
        grab_percent = 15

    if AM_PM_ER == "AM":                                                     # AM or PM or ER percentage
        AM_PM_ER = 23
    elif AM_PM_ER == "ER":
        AM_PM_ER = 11
    elif AM_PM_ER == "PM":
        AM_PM_ER = 0

    if days_until_trip > 8640:                                                # if it's more than 6 days and 10 hours then
        days_until_trip = 8640
    days_until_trip_percent = days_until_trip * 0.0020833

    weekend_holiday_percent = t.holiday(u.block_length, t.month_in_RAL, t.day_in_RAL, t.year_in_RAL)   # block length, month, day, year (this order)

    def score():
        final_score = open_time_percent + grab_percent + AM_PM_ER + days_until_trip_percent + weekend_holiday_percent
        return round(final_score, 2)

    final_result = score()
    print(f"Final Score: {final_result}")  # still shows in terminal
    return final_result  

if __name__ == "__main__":
    run_all()
