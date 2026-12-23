from openpyxl import workbook
from icalendar import Calendar, Event
from datetime import datetime, timezone, timedelta
from zoneinfo import ZoneInfo
from pathlib import Path
import pandas as pd

startDates = {
    "A": [2026,8,20],
    "B": [2026,10,19],
    "C": [2027,1,13],#todo get a way by asking or fetching 
    "D": [2027,3,15],
    "Fall Semester": [2026,8,20],
    "Spring Semester": [2027,1,13]
}
endDates = {
    "A": [2026,10,9],
    "B": [2026,12,11],
    "C": [2027,3,5],
    "D": [2027,5,5],
    "Fall Semester": [2026,12,11],
    "Spring Semester": [2027,5,5]
}

dayCodes ={
    "M": "MO",
    "T": "TU",
    "W": "WE",
    "R": "TH",
    "F": "FR",
    "S": "SA",
    "U": "SU"
}


def findPeriod(text,table):
    for key in table:
        if key in text:
            return key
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
    # time and there fore days is like "W | 2:00 PM - 2:50 PM"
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
    #if two events happen same day same time and with the same description remove one of them
    #We need to remove duplicates since we know the size is marginal we can go for exponential run time to keep memory costs low
    newEventsList = []
    for i in range(0, len(eventsList)-1):
        addThisEvent = True
        eventI = eventsList[i]

        for j in range(i+1, len(eventsList)-1):
            eventJ = eventsList[j]
            if (eventI.description == eventJ.description):#Since the description is only goverened by the excel and this program at this point its safe to assume if the description is the same we can confirm the class is double counted
                addThisEvent = False#We dont add the event since its a duplicate

        if(addThisEvent):
            newEventsList.append(eventI)

    return newEventsList



def parse_wd_excel (filepath, output):
    cal = Calendar()

    cal.add("prodid", "-//workday2ics//EN")
    cal.add("version", "2.0")


    sheet = pd.read_excel(filepath)

    eventsList = []

    for x in range(1,sheet.index.size):
        event = Event()
        event.summary = getCourseName(sheet.iat[x,1]) + " - " + sheet.iat[x,2]


        event.description =  sheet.iat[x,1] + " - " +  sheet.iat[x,2] + " with professor: " + str(sheet.iat[x,5])

        event.location = sheet.iat[x,4]

        periodKey = findPeriod(sheet.iat[x,0],startDates)
        start = startDates.get(periodKey)
        startTimeAndEndTime = getStartTimeAndEndTime(sheet.iat[x,3])   


        end = endDates.get(periodKey)    

        tz = ZoneInfo('America/New_York')

        until = datetime(end[0],end[1],end[2], 23,59,59,tzinfo=tz)


        event.add("dtstart", datetime(start[0], start[1], start[2],
                              convertTo12Hour(startTimeAndEndTime[0]),
                              int(getMinute(startTimeAndEndTime[0])), 0, tzinfo=tz))
        event.add("dtend", datetime(start[0], start[1], start[2],
                            convertTo12Hour(startTimeAndEndTime[1]),
                            int(getMinute(startTimeAndEndTime[1])), 0, tzinfo=tz))
        event.add("rrule", 
                  {"freq" : "weekly",
                    "byday" : getDays(sheet.iat[x,3]),
                    "until": until})
        eventsList.append(event)

    #handle double counted courses
    eventsList = handleDoubleCounting(eventsList)
    
    #now we add to the calendar
    for event in eventsList:
        cal.add_component(event)

   # out = Path.home() / "Downloads" / "schedule.ics"
    with open(output, "wb") as f:
        f.write(cal.to_ical())
    print(f"Saved to {output}")