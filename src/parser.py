import uuid

from icalendar import Calendar, Event, Timezone, TimezoneDaylight, TimezoneStandard
from datetime import datetime, timezone, timedelta, date
from zoneinfo import ZoneInfo
from pathlib import Path
import tomllib
import pandas as pd

dayCodes ={# this exact order is important do not manipulate
    "M": "MO",
    "T": "TU",
    "W": "WE",
    "R": "TH",
    "F": "FR",
    "S": "SA",
    "U": "SU"
}
skippedClassesDuringParse = False # global var


def findTerm(text,table):
    for key in table:
        if str(key[0]) in text:
            return key[0]
    return None


def getStartTimeAndEndTime(meetingPeriod):
    if(meetingPeriod == None or isinstance(meetingPeriod,float)): return None
    meetingPeriod = meetingPeriod.split("|") # gets i.e "2:00 PM - 2:50 PM"
    if(len(meetingPeriod) >=2):#this is a valid split
        meetingPeriod = meetingPeriod[1]
        meetingPeriod = meetingPeriod.split("-") #splits "2:00 PM " and " 2:50 PM"
        if(len(meetingPeriod) >=2):#this is a valid split
            meetingPeriod[0] = meetingPeriod[0].strip() #makes first one "2:00 PM"
            meetingPeriod[1] = meetingPeriod[1].strip() #makes second one "2:50 PM"
            return [meetingPeriod[0], meetingPeriod[1]]
    return None #one or more splits were invalid Consider async or no meeting pattern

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

def convertTo24Hour(time):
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
            if ((eventI.description == eventJ.description) and (eventI["dtstart"] == eventJ["dtstart"]) and (eventI.get("rrule") == eventJ.get("rrule")) ):#Since the description is only goverened by the excel and this program at this point its safe to assume if the description is the same we can confirm the class is double counted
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
        eventsList.append(addAllDayEventLabel(dateOfEvent,key))
    return eventsList

def addAllDayEventLabel(dateStart,summary):
        event = Event()
        event.add("dtstart", date(dateStart[0],dateStart[1],dateStart[2]))
        event.add("dtend", date(dateStart[0],dateStart[1],dateStart[2]) + timedelta(days=1))
        event.summary = summary
        event.add("transp", "TRANSPARENT")
        return event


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
    while(exDate <= endBreakDate):
        breakDays.append(exDate)
        exDate = exDate + timedelta(days=1)

    return breakDays

def newOneTimeEvent(startDateTime,endDateTime,summary,description,location):
    event = Event()
    event.summary = summary
    event.description = description
    event.location = location
    event.add("dtstart",startDateTime)
    event.add("dtend", endDateTime)
    return event
    

def parse(data,config):
    cal = Calendar()

    cal.add("prodid", "-//workday2ics//EN")
    cal.add("version", "2.0")

    eventsList = []
    sheet = pd.read_excel(data)

    
    if(sheet.empty):
        print("Empty excel sheet")
        return None
    
    if(sheet.get("Unnamed: 0") is None or sheet.get("Unnamed: 0")[0] != "Academic Period" ):#Unamed: 0 is the academic period
        print("improper workday excel sheet")
        return None
    
    global skippedClassesDuringParse
    skippedClassesDuringParse = False
    
    configPath = config/ "termConfig.toml"
    
    with configPath.open("rb") as f:
        config = tomllib.load(f)

    acadYear = getCorrectConfigYear(sheet.iat[2,0]) #check if config has year if not do something

    isValidYear = False
    for validYear in config.items():
        validYear = validYear[0]
        if(acadYear == str(validYear)):
            isValidYear = True
    
    
    if(not isValidYear):#This is an invalid term
        print("No data in termConfig.toml matches year: " + acadYear + " update termConfig.toml to fix")
        return None

    for x in range(1,sheet.index.size):
        event = Event()

       

        event.summary = getCourseName(sheet.iat[x,1]) + " - " + sheet.iat[x,2]


        event.description =  sheet.iat[x,1] + " - " +  sheet.iat[x,2] + " with professor: " + str(sheet.iat[x,5])

        event.location = sheet.iat[x,4]

        term = findTerm(sheet.iat[x,0],config[acadYear]["start"].items())
        if(term != None):
            start = config[acadYear]["start"][str(term)]
            termStart = config[acadYear]["start"][str(term)]
            #check if meeting pattern is a thing if not skip
            startTimeAndEndTime = getStartTimeAndEndTime(sheet.iat[x,3])   
            #its async or online or doesnt have a meeting pattern
            if(startTimeAndEndTime !=  None): 

                end = config[acadYear]["end"][term] 

                tz = ZoneInfo('America/New_York')
                utc = timezone.utc

                until = datetime(end[0],end[1],end[2], 23,59,59, tzinfo=tz).astimezone(utc)

                exdates = []
                extraDays = []

                # Move the start to the first day this class actually meets
                days = getDays(sheet.iat[x,3])
                firstOccurence = datetime(*start)
                while list(dayCodes.values())[firstOccurence.weekday()] not in days:
                    firstOccurence += timedelta(days=1)
                start = [firstOccurence.year, firstOccurence.month, firstOccurence.day]

                startTime = [convertTo24Hour(startTimeAndEndTime[0]),int(getMinute(startTimeAndEndTime[0])), 0]
                endTime = [convertTo24Hour(startTimeAndEndTime[1]),int(getMinute(startTimeAndEndTime[1])), 0]
                                               # year   month      day      hour          minute        second        timezone
                event.add("dtstart", datetime(start[0], start[1], start[2], startTime[0], startTime[1], startTime[2], tzinfo=tz))
                event.add("dtend", datetime(  start[0], start[1], start[2], endTime[0],   endTime[1],   endTime[2],   tzinfo=tz))

                event.add("rrule", 
                          {"freq" : "weekly",
                            "byday" : days,
                            "until": until})

                #Takes holidays and wellness days off of the schedule
                exdates = exdates + addOffDays(config[acadYear]["exclude"].items(),startTime,tz)


                for swapDay, swapDates in config[acadYear]["scheduleSwap"].items():
                    for swapDate in swapDates:

                        day = date(*swapDate)

                        #Check if date is in this events term
                        if(day >= date(*termStart) and day <= date(*end)):
                            #Does this event usually meet on this day?
                            meetsOnDayNormally =  list(dayCodes.values())[day.weekday()] in days

                            #Does this swapDay appear in the events regular days
                            meetsOnSwapDay = swapDay in days

                            startSwap = datetime(swapDate[0],swapDate[1],swapDate[2],startTime[0],startTime[1],startTime[2],tzinfo=tz)
                            endSwap =  datetime(swapDate[0],swapDate[1],swapDate[2],endTime[0],endTime[1],endTime[2],tzinfo=tz)
                            if(meetsOnDayNormally and not meetsOnSwapDay): #Meets on day and but not on proposed swap day? Then remove
                                exdates.append(startSwap)
                            elif(meetsOnSwapDay and not meetsOnDayNormally): # this meets on swap day and isnt in the day normally so add it
                               extraDays.append(newOneTimeEvent(startSwap,endSwap,event.summary,event.description,event.location))

                            #If both true we dont need to do extra work that day is supposed to be there
                            #If both are false the day shouldnt appear



                if("Semester" in str(term)): #asking if this term is a semester
                    exdates = exdates + removeSemesterClassesDuringTermBreaks(str(term), config,acadYear,startTime,tz)

                exdates = sorted({d for d in exdates
                          if date(*start) <= d.date() <= date(*end)
                          and list(dayCodes.values())[d.weekday()] in days})
                if exdates:
                    event.add("exdate", exdates)


                eventsList.append(event) # adds the event

                for newEvent in extraDays:#adds the extradates acts as rdate
                    eventsList.append(newEvent)
            else:
                print("Class: " + event.summary + " might be asynchronous or invalid meeting period skipping..." )
                 
                skippedClassesDuringParse = True
                continue
        else:
            print("Couldnt find term for class: " + event.summary + " skipping..." )

            skippedClassesDuringParse = True
            continue


    #handle double counted courses
    eventsList = handleDoubleCounting(eventsList)

    #Adds an all day event to show why there are no classes that day
    eventsList = addOffDayLabels(config[acadYear]["exclude"].items(),eventsList)

    #Adds an all day event to days with different schedule
    for dayToLabel, dates in config[acadYear]["scheduleSwap"].items():
        for swapDate in dates:
            eventsList.append(addAllDayEventLabel(swapDate, "Today follows a " + dayToLabel + " schedule"))


    #now we add to the calendar
    for event in eventsList:
        key = f"{event.get('description', event.get('summary'))}|{event['dtstart'].dt.isoformat()}"
        event.add("uid", str(uuid.uuid5(uuid.NAMESPACE_URL, key)))
        event.add("dtstamp", datetime.now(timezone.utc))
        cal.add_component(event)

    cal.add('X-WR-TIMEZONE', 'America/New_York')
    vtz = Timezone()
    vtz.add("tzid", "America/New_York") # This is from ai to help me with an outlook DayLights saving time issue.
    for cls, name, month, week, before, after in [
        (TimezoneDaylight, "EDT", 3, "2SU", -5, -4),
        (TimezoneStandard, "EST", 11, "1SU", -4, -5),
    ]:
        part = cls()
        part.add("dtstart", datetime(2007, month, 11 if month == 3 else 4, 2))
        part.add("rrule", {"freq": "yearly", "bymonth": month, "byday": week})
        part.add("tzoffsetfrom", timedelta(hours=before))
        part.add("tzoffsetto", timedelta(hours=after))
        part.add("tzname", name)
        vtz.add_component(part)
    cal.add_component(vtz)

    return cal
    
def parseFromCli (filepath, output, config):
    cal = parse(filepath,config)
    if(cal == None):
        print("Error with parsing this file check above for further clarification")
        return None
    else:
        # out = Path.home() / "Downloads" / "schedule.ics"
         with open(output, "wb") as f:
             f.write(cal.to_ical())
         print(f"Saved to {output}")

def parseFromWeb(data,config):
    cal = parse(data,config)
    if(cal == None):
        print("Error with parsing this file check above for further clarification")
        return None
    else:
        return cal.to_ical().decode("utf-8")

def skippedClass():
    return skippedClassesDuringParse

