from openpyxl import workbook
from icalendar import Calendar, Event
from datetime import datetime, timezone, timedelta, date
from zoneinfo import ZoneInfo
from pathlib import Path
import tomllib
import pandas as pd
import sys
import array

dayCodes ={
    "M": "MO",
    "T": "TU",
    "W": "WE",
    "R": "TH",
    "F": "FR",
    "S": "SA",
    "U": "SU"
}


def findTerm(text,table):
    for key in table:
        if str(key[0]) in text:
            return key[0]
    return None


def getStartTimeAndEndTime(meetingPeriod):
    meetingPeriod = meetingPeriod.split("|")[1] # gets i.e "2:00 PM - 2:50 PM"
    meetingPeriod = meetingPeriod.split("-") #splits "2:00 PM " and " 2:50 PM"
    meetingPeriod[0] = meetingPeriod[0].strip() #makes first one "2:00 PM"
    meetingPeriod[1] = meetingPeriod[1].strip() #makes second one "2:50 PM"

    return [meetingPeriod[0], meetingPeriod[1]]

def getHour(time):
    #time is "12:00"
    time = time.split(":") # gets "12" and "00"
    time = time[0].strip() # confirms no whitespaces on "12" and gives 12
    return time # returns "12"

def getMinute(time):
    #time is "12:00"
    time = time.split(":") # gets "12" and "00"
    time[1] = time[1].split(" ")[0] #if PM or AM is there remove it and take the "00"
    time[1] = time[1].strip() #confirms no whitespaces
    return time[1] # returns "00"

def convertTo12Hour(time):
    time = time.strip()
    time = time.split(" ")
    suffix = time[1]

    hour = getHour(time[0])
    if(suffix == "PM"):
        if(hour != "12"):
            return int(hour)  + 12
        return 12
    else:
        if(hour != "12"):
            return int(hour)
        return 0

def getDays(time):
    # time and therefore days is like "W | 2:00 PM - 2:50 PM"
    days = time
    days = days.split("|") # gets "W " and "2:00 PM - 2:50 PM"
    days = days[0] # selects "W "
    days = days.strip()# now we just have  i.e : "M-T-R-F" or "W"
    #now we have to convert each to codes

    daysInCodes = []

    days = days.split("-") #Splits each by day if singular it creates a singleton array containing that char
    numDays = len(days)
    daysInCodes = []

    for day in days:
        daysInCodes.append(dayCodes.get(day))

    return daysInCodes

def getCourseName(courseDef):
    courseDef = courseDef.split('-')
    return courseDef[len(courseDef)-1].strip()


def handleDoubleCounting(eventsList):
    #if two events happen same day same time and have teh same course description and with the same description remove one of them
    #We need to remove duplicates since we know the size is marginal we can go for exponential run time to keep memory costs low
    newEventsList = []
    for i in range(0, len(eventsList)):
        addThisEvent = True
        eventI = eventsList[i]

        for j in range(i+1, len(eventsList)):
            eventJ = eventsList[j]
            if ((eventI.description == eventJ.description) and (eventI["dtstart"] == eventJ["dtstart"]) and (eventI["rrule"] == eventJ["rrule"]) ):#Since the description is only goverened by the excel and this program at this point its safe to assume if the description is the same we can confirm the class is double counted
                addThisEvent = False#We dont add the event since its a duplicate

        if(addThisEvent):
            newEventsList.append(eventI)

    return newEventsList


def getCorrectConfigYear(academicPeriod):
   #Get the first entry and check its academic Period
   #If its Spring get the year and subtract it so we use that academic calendar I.e 2027 Spring C Term we want 2026 not 2027
   if("Spring" in str(academicPeriod)):
       academicPeriod = academicPeriod.strip()
       academicPeriod = academicPeriod.split(" ")
       academicPeriod = academicPeriod[0]#This is the number like 2027
       return  str((int(academicPeriod) - 1))
   else:
       #This must be a Fall calendar
       academicPeriod = academicPeriod.strip()
       academicPeriod = academicPeriod.split(" ")
       academicPeriod = academicPeriod[0]#This is the number like 2026
       return academicPeriod

def addOffDays(excludeDates,eventStartTime,tz):
    offDays = []
    for tuple in excludeDates:
        date = tuple[1] #sets to value not the key and value
        offDays.append(datetime(date[0],date[1],date[2],eventStartTime[0],eventStartTime[1],eventStartTime[2], tzinfo = tz))
    return offDays

def addOffDayLabels(excludeDates,eventsList):
    for tuple in excludeDates:
        key = tuple[0]#sets to key
        dateOfEvent = tuple[1] # sets to date
        event = Event()
        event.add("dtstart", date(dateOfEvent[0],dateOfEvent[1],dateOfEvent[2]))
        event.add("dtend", date(dateOfEvent[0],dateOfEvent[1],dateOfEvent[2]) + timedelta(days=1))
        event.summary = key
        event.add("transp", "TRANSPARENT")
        eventsList.append(event)
    return eventsList

def removeSemesterClassesDuringTermBreaks(term,config,acadYear,startTime,tz):
    #Check if fall sem or spring sem and then get the range of days between and add exdates for each
    
    breakDays = []
    if("Fall" in term):
        startBreakDate = config[acadYear]["end"]["A"]
        endBreakDate = config[acadYear]["start"]["B"]
    else:
        startBreakDate = config[acadYear]["end"]["C"]
        endBreakDate = config[acadYear]["start"]["D"]
    startBreakDate = datetime(startBreakDate[0],startBreakDate[1],startBreakDate[2],startTime[0],startTime[1],startTime[2],tzinfo=tz) + timedelta(days=1)
    endBreakDate = datetime(endBreakDate[0],endBreakDate[1],endBreakDate[2],startTime[0],startTime[1],startTime[2],tzinfo=tz) - timedelta(days=1)

    exDate = startBreakDate
    while(exDate != endBreakDate):
        breakDays.append(exDate)
        exDate = exDate + timedelta(days=1)

    return breakDays


def parse_wd_excel (filepath, output):
    cal = Calendar()

    cal.add("prodid", "-//workday2ics//EN")
    cal.add("version", "2.0")


    sheet = pd.read_excel(filepath)

    eventsList = []



    if getattr(sys, "frozen", False):
        BASE_DIR = Path(sys._MEIPASS)
    else:
        BASE_DIR = Path(__file__).resolve().parent.parent

    CONFIG_PATH = BASE_DIR / "termConfig.toml"

    with CONFIG_PATH.open("rb") as f:
        config = tomllib.load(f)

    acadYear = getCorrectConfigYear(sheet.iat[2,0])

    for x in range(1,sheet.index.size):
        event = Event()
        event.summary = getCourseName(sheet.iat[x,1]) + " - " + sheet.iat[x,2]


        event.description =  sheet.iat[x,1] + " - " +  sheet.iat[x,2] + " with professor: " + str(sheet.iat[x,5])

        event.location = sheet.iat[x,4]

        term = findTerm(sheet.iat[x,0],config[acadYear]["start"].items())
        start = config[acadYear]["start"][str(term)]
        startTimeAndEndTime = getStartTimeAndEndTime(sheet.iat[x,3])   


        end = config[acadYear]["end"][term] 

        tz = ZoneInfo('America/New_York')

        until = datetime(end[0],end[1],end[2], 23,59,59, tzinfo=tz)

         # Move the start to the first day this class actually meets
        days = getDays(sheet.iat[x,3])
        first = datetime(*start)
        while list(dayCodes.values())[first.weekday()] not in days:
            first += timedelta(days=1)
        start = [first.year, first.month, first.day]

        startTime = [convertTo12Hour(startTimeAndEndTime[0]),int(getMinute(startTimeAndEndTime[0])), 0]
        endTime = [convertTo12Hour(startTimeAndEndTime[1]),int(getMinute(startTimeAndEndTime[1])), 0]
                                       # year   month      day      hour          minute        second        timezone
        event.add("dtstart", datetime(start[0], start[1], start[2], startTime[0], startTime[1], startTime[2], tzinfo=tz))
        event.add("dtend", datetime(  start[0], start[1], start[2], endTime[0],   endTime[1],   endTime[2],   tzinfo=tz))

        event.add("rrule", 
                  {"freq" : "weekly",
                    "byday" : getDays(sheet.iat[x,3]),
                    "until": until})

        event.add("EXDATE",addOffDays(config[acadYear]["exclude"].items(),startTime,tz))

        if("Semester" in str(term)): #asking if this term is a semester
            event.add("EXDATE", removeSemesterClassesDuringTermBreaks(str(term), config,acadYear,startTime,tz))
        eventsList.append(event)



    #handle double counted courses
    eventsList = handleDoubleCounting(eventsList)

    #Adds an all day event to show why there are no classes that day
    eventsList = addOffDayLabels(config[acadYear]["exclude"].items(),eventsList)

    #now we add to the calendar
    for event in eventsList:
        cal.add_component(event)

   # out = Path.home() / "Downloads" / "schedule.ics"
    with open(output, "wb") as f:
        f.write(cal.to_ical())
    print(f"Saved to {output}")