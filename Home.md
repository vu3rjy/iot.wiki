
'==========================================================================

'

' VBScript Source File -- Created'

' NAME: Automate Remediation

'

' AUTHOR: Bhaskara Raju 

 

' DATE  : 14s Aug sf 2023

 

'

' COMMENT:

'                     Automated script for                Server healthcheck report includes CPU/MEM/DISK/Uptime etc

'                               

'

 

'"

'==========================================================================

'Option Explicit

on error resume next

public ex, file9,file8, struser, strp,struser1, udomain, security9, objWMIService, objswbemlocator, MS9,app2, x9,serv2,t,stk, apptk,pptk, rrtk,arg1

Const ForReading = 1

Const ForAppending = 8

Const adVarChar = 200

 

 

WScript.Timeout = 1200

 

 

set ex=createobject("wscript.shell")

tempfolder=ex.ExpandEnvironmentStrings( "%TEMP%" )

udomain=ex.ExpandEnvironmentStrings( "%USERDOMAIN%" )

struser1=ex.ExpandEnvironmentStrings( "%USERNAME%" )

 

 

struser1=udomain&"\"&struser1

file9=".\report.log"

file2=tempfolder&"\B-eXpert_result.log"

file8=".\remote-execute.log"

 

errdesc = now&"SERVER NAME,  PLATFORM, DOMAIN, OS NAME, SERVICE PACK,  UPTIME, CPU Usage, MEMORY USAGE, Free Disk in %, Automatic Services Stopped "

writefile file9,errdesc

 

 

p1=wscript.Arguments.count

 

 

 

 

 

 

if p1>=4 then

 

stk=trim(wscript.Arguments(3))

 

stk=trim(ucase(stk))

 

 

 

 

s11=instr(stk,"/SERVICE:")

a11=instr(stk,"/APPLICATION:")

pt11=instr(stk,"/PATCH:")

r11=instr(stk,"/PROCESS:")

e11=instr(stk,"/RUN:")

 

p11=instr(stk,"/password:")

 

 

 

if s11>0 then

ss1=mid(stk,s11,60)

stkx=split(ss1,":")

 

stk=stkx(1)

 

arg1=1

end if

 

if a11>0 then

aa1=mid(stk,a11,60)

aax=split(aa1,":")

stk=aax(1)

arg1=2

end if

 

 

if pt11>0 then

 

pp1=mid(stk,pt11,60)

ppx=split(pp1,":")

stk=ppx(1)

arg1=3

 

 

 

 

end if

 

 

 

if r11>0 then

 

rr1=mid(stk,r11,60)

 

 

rrx=split(rr1,":")

 

 

stk=rrx(1)

arg1=4

 

end if

 

 

if E11>0 then

 

 

 

 

 

stk=replace(stk,"/RUN:", "")

 

 

 

arg1=5

 

 

 

 

end if

 

 

 

 

 

 

end if

 

 

 

 

 

if p1>=4  or p1=3 then

 

 

if p1=3 then

stk=0

 

end if

 

 

 

utk1=trim(wscript.Arguments(1))

 

t=trim(wscript.Arguments(0))

 

 

 

utk1=trim(lcase(utk1))

 

u11=instr(utk1,"/user:")

uu1=mid(utk1,u11,60)

uukx=split(uu1,":")

struser=uukx(1)

 

 

 

 

ptk1=trim(wscript.Arguments(2))

 

 

p11=instr(ptk1,"/password:")

pp1=mid(ptk1,p11,60)

ppkx=split(pp1,":")

strp=ppkx(1)

 

 

 

 

sname=trim(wscript.Arguments(0))

'struser=trim(wscript.Arguments(1))

'strp=trim(wscript.Arguments(2))

 

 

 

 

 

x9="N"

 

else

 

 

if p1= o then

 

s=GetPassword("B-eXpert Tool")

 

 

 

 

 

 

 

MS9="MS_409"

 

 

 

 

 

 

 

 

u=split(s,"+")

 

 

 

 

t=trim(u(0))

 

struser=trim(u(1))

strp=u(2)

 

 

if len (strp)> 5 then

 

ln1=now&"Script executing with splash window "&sname

 

writefile file2, ln1

security9=1

 

end if

 

 

if strp="" then

 

ln1=now&"Script executing using default login security  "&sname

 

writefile file2, ln1

 

security9=0

 

end if

 

 

 

end if

 

 

 

end if

 

 

 

 

 

 

 

 

 

 

 

 

 

Set ex = CreateObject("wscript.shell")

set objswbemlocator=CreateObject("Wbemscripting.SWbemlocator")

 

 

 

             t=trim(ucase(t) )

 

  tt=ping (t)

                

 

  if tt=true then

 

 

 

 

m88=mconnect(t)

 

 

 

main t, struser, strp

 

 

 

 

 

ln1= "Script executed successfully ...Thanks All"

 

writefile file2, ln1

 

 

if mm88<>0 then

ln1=now&","&t&",WMI Connection issue -  "&mm88

 

writefile file2, ln1

 

 

end if

 

 

else

    

 

   if tt = false then

  errdesc = now&", System " &t&", not pingable"

  writefile file9,errdesc

    

end if

 

 

 

if x9<>"N" then

msgbox "Thank you for using BeXpert Script Tool ..."

end if

 

 

 

  end if

 

 

ln1=now&" bXpert script executed on machine "&sname&" with commnad arguments #"&stk

 

writefile file2, ln1

 

wscript.quit

 

 

 

 

 

'************************************************************  Main *************************************

Function main(t, struser,strp)

 

            

             

             

             

 

 

 

 

 

 

 

        Set objFSO1 = CreateObject("Scripting.FileSystemObject")

 

           

     set objFile1 = objFSO1.CreateTextFile(".\" & t & "_CONFIG.html", True)

 

       

             objFile1.WriteLine("<html>")

objFile1.WriteLine("<head>")

objFile1.WriteLine("<title>B-eXpert System Report " & strComputerName)

objFile1.WriteLine("Generated: " & Date() & " " & Time() & "</title>")

objFile1.WriteLine("</head>")

 

 

objFile1.WriteLine("<style>BODY{background-color:Lavender ;}TABLE{font-size: 10pt; font-family: arial;}TH{background-color: buttonface; font-decoration: bold;}</style></head><body>")

objFile1.WriteLine("<h1><color=""blue""><center>Report generated: " & Date() & " " & Time() & "</center></h1>")

objFile1.WriteLine("</color><br>")

 

 

           

    ostatus= "Online "

    

        

        

        

             

                                

 

                s9=sinfo(t)

                

                

                os9=osinfo(t)

               

                

               

                dspace9=diskspace(t)

                'n9=nic(t)

                pt3=top3memory(t)

                'usr9=userstatus(t)

                ucpu9=getcpu(t)

                memu9=getmemory(t)

 

                               

                                servauto9=servauto(t)

                                

 

                'msgbox mem9

               

               

                

                ss9=split(s9, ",")

                ssu9=ubound(ss9)

               

                

                fmem=(((ss9(2) -memu9))/ss9(2))*100

                'msgbox fmem

               

                oss9=split(os9, ",")

                ossu9=ubound(oss9)

               

                dss9=split(dspace9, ",")

                dssu9=ubound(dss9)

               

                

                

                 pss9=split(pt3, "MB")

                pssu9=ubound(pss9)

 

 

                               

 

               

 

             Select case arg1

  

                                                case 1

 

                                                                if len(stk)>3 then

                                               

                

                                               sstk=test9(t,stk)

 

 

                              

                                if sstk = "OK" then

 

                                sstk9="Running "

                                                                else

 

                                                                sstk9="Not running "

                

                                end if

               

                                end if

               

   case 2

 

 

 

 

               

   case 3

 

if len(stk)>=3 then

  

 sstk=qfestatus(t,stk)

 

if sstk = "True" then

 

                                sstk9="Installed "

 

 

else

                sstk9="Not installed "

                                end if

 

end if

               

case 4

         

 

                                                                if len(stk)>3 then

                                               

                

                                               sstk=processcount(t,stk)

 

 

 

 

                                                                sstkx=split(sstk, "|")

                                                                                

                                                                stku9=ubound(sstkx)

 

                              

 

                                if ( stku9>0) then

 

                                sstk9=stk&" running - "&sstkx(1)&" instances "

                                                               

 

                                                                else

 

                                                                sstk9=stk&" not running "

               

                                end if

               

                                end if

 

                                                               

case 5

 

 

if len(stk)>=3 then

 

 

cmd1="cmd /c "&stk

 

   'msgbox cmd1

ee9=run(t,cmd1)

 

 

if ee9 > 1000 then

 

                                sstk9="bXpert:Remote command#"&stk&" execution successful on server "&t&" - "&ee9

 

 

else

                sstk9="bXpert:Remote command #"&stk&" unsuccessful on server "&t&" -err "&ee9

                                end if

 

le9=now&", "&sstk9

 

ex.LogEvent 4,le9

writefile file8,le9

writefile file2,le9

 

end if

     

 

 

 

 

case else

                

End select    

                                

 

 

                               

               

                               

                

                if ssu9=3 and len(s9)>18 then

               

                objFile1.WriteLine("<table BORDER=1>")

objFile1.WriteLine("<h2>System Info</h2><hr><tr bgcolor=""yellow""><td align=center><b>Host Name</b></td><td align=center><b>Make</b></td><td align=center><b>Memory</b></td><td align=center><b>Domain</b></td></tr>")    

 

                objFile1.WriteLine("<tr>")

    objFile1.WriteLine( "<td>" & ss9(0) & "</td>")

    objFile1.WriteLine( "<td>" & ss9(1)  & "</td>")

   objFile1.WriteLine( "<td>" & ss9(2)  & "</td>")

      objFile1.WriteLine( "<td>" & ss9(3)  & "</td>")  

          

       objFile1.WriteLine("</tr></table><p>") 

       

           

            

                end if

                

                 

                if ossu9=2 and len(os9)>18 then

                objFile1.WriteLine("<table BORDER=1>")

objFile1.WriteLine("<h2>OS Info</h2><hr><tr bgcolor=""yellow""><td align=center><b>OS Name</b></td><td align=center><b>Service Pack</b></td><td align=center><b>Up-time</b></td><td align=center><b>CPU Usage %</b><td align=center><b>Memory Usage %</b></tr>")            

 

                objFile1.WriteLine("<tr>")

            

    objFile1.WriteLine( "<td>" & oss9(0) & "</td>")

    objFile1.WriteLine( "<td>" & oss9(1)  & "</td>")

   objFile1.WriteLine( "<td>" & oss9(2)  & " </td>")

   objFile1.WriteLine( "<td>" & ucpu9  & " %</td>")

    objFile1.WriteLine( "<td>" & fmem  & "</td>")

       objFile1.WriteLine("</tr></table><p>") 

       

                objFile1.WriteLine("</tr></table><p>") 

                end if

                

 

if dssu9=2 and len(s9)>18 then

               

                objFile1.WriteLine("<table BORDER=1>")

               

                objFile1.WriteLine("<h2>Disk Info</h2><hr><tr bgcolor=""yellow""><td align=center><b>Disk Size</b></td><td align=center><b>Free Disk Space</b></td><td align=center><b>Free Disk %</b></td></tr>")            

 

               

                

                objFile1.WriteLine("<tr>")

    objFile1.WriteLine( "<td>" & dss9(0) & "</td>")

    objFile1.WriteLine( "<td>" & dss9(1)  & "</td>")

  objFile1.WriteLine( "<td>" & dss9(2)  & "%</td>")

          

       objFile1.WriteLine("</tr></table><p>") 

       

           

            

                end if

                

             

                

                if pssu9=3 and len(pt3)>10 then

               

                objFile1.WriteLine("<table BORDER=1>")

objFile1.WriteLine("<h2>Top 3 Memory Usage Applications</h2><hr><tr bgcolor=""yellow""><td align=center><b>Process#1</b></td><td align=center><b>Process#2</b></td><td align=center><b>Process#3</b></td></tr>")            

 

                objFile1.WriteLine("<tr>")

    objFile1.WriteLine( "<td>" & pss9(0) & "</td>")

    objFile1.WriteLine( "<td>" & pss9(1)  & "</td>")

   objFile1.WriteLine( "<td>" & pss9(2)  & "</td>")

         objFile1.WriteLine( "<td>" & pss9(3)  & "</td>")

         

       objFile1.WriteLine("</tr></table><p>") 

       

           

            

                end if

 

 

if len(servauto9)>4  then

                

                 objFile1.WriteLine("<table BORDER=1>")

objFile1.WriteLine("<h2>Automatic services not running </h2><hr><tr bgcolor=""yellow""><td align=center><b>Services not running</b></td></tr>")

objFile1.WriteLine("<tr>")

    objFile1.WriteLine( "<td>" & servauto9& "</td>")

objFile1.WriteLine("</tr></table><p>")

 

                 end if

 

 

 

 

 

 

                  'c9=capevent(t)

         

                

                

         errdesc = now&", "&t&", "&s9&", "&os9 &", "&n9&", free disk space % "&dspace9 &" Top 3 Memory Usage Apps:,"&pt3

 

 

                                'msgbox errdesc

 

        errdesc = now&", "&ss9(0)&", "&ss9(1)&", "&ss9(2)&", "&ss9(3)&", "&oss9(0)&", "&oss9(1)&", "&oss9(2)&", "& ucpu9&", "&fmem&", "&dss9(2)&" "&stk&" "&sstk9

                writefile file9,errdesc

               

     if x9<> "N" then           

QuestionToMessageBox="Do you want to generate detailed system report [y/n]"

 

 

 

 

y9 = MsgBox(QuestionToMessageBox, vbYesNo, "bXpert Tool")

 

 

end if

 

    If y9 = vbNo  Then

 

                ln1= now&" WMI data colleted on "&t

 

                                writefile file2,errdesc

             

         

    Else

   

         if x9<>"N" then

   

        

               

                 c9=capevent(t)

 

               

                

                

                 if len(c9)>3  then

                

                 objFile1.WriteLine("<table BORDER=1>")

objFile1.WriteLine("<h2>System Events</h2><hr><tr bgcolor=""yellow""><td align=center><b>System Events</b></td></tr>")

objFile1.WriteLine("<tr>")

    objFile1.WriteLine( "<td>" & c9 & "</td>")

objFile1.WriteLine("</tr></table><p>")

 

                 end if

                 

                 

                cmd1="cmd /c systeminfo /FO csv /s "&t&" /u "&struser& " /p "&strp&" > "&t&"_info.csv"

               

                ex.run(cmd1)

               

 

 

 

                end if

 

    End If

 

 

 

         

 

 

 

 

  

 

 

 

 

End Function

 

 

 

 

'***********************************************************Scriptpath **************************

Function ScriptPath()

 

            ScriptPath = Mid(wscript.ScriptFullName,1,inStrRev(wScript.ScriptFullName,"\"))

End Function

'************************************************************* ping test*****************************************

 

Function ping(ByVal hostname)

 

         'msgbox hostname

        set ex = CreateObject("wscript.shell")

        ping = Not CBool(ex.run("ping -n 1 " & hostname, 0, True))

    End Function

 

 

 

'************************************************* Output file **********************************

Function writefile(sLogFilePath, sLogMessage)

 

            'Create File System Object

 

            Dim oFSO

            Set oFSO = CreateObject("Scripting.FileSystemObject")

 

            'Open Log File

            Dim oTextFile

            Set oTextFile = oFSO.OpenTextFile(sLogFilePath, ForAppending,True)

 

            'Write Message

            oTextFile.WriteLine sLogMessage

 

            'Cleanup

            oTextFile.Close

            Set oTextFile = Nothing

            Set oFSO = Nothing

End Function

 

'******************************************** mask ***********************************

 

'******************************************** mask ***********************************

 

 

 

    '****************************************************** check diskspace ***********************************

    function diskspace(cname)

    'on error resume next

 

 

 

    

 

 

 

 

 

 

 

   

 

      Set coldisks = objWMIService.ExecQuery("SELECT * FROM Win32_LogicalDisk")

 

 

 

    For Each objDisk in colDisks

 

          

 

       if objDisk.DeviceID = "C:" then

 

                    l1=((objDisk.Size)/1024/1024/1024)

                   

                    

                     l2=((objDisk.FreeSpace)/1024/1024/1024)

                   

                    

                    

    end if

    Next

 

 

    l3=(l1-l2)/l1*100

   

    diskspace=left(l1,5) &","&left(l2,5) &","&left(l3,3)

 

    end function

 

 

 

   

 

 

 

'****************************************************** ServiceStatus ***********************************

    function test9(t,serv2)

    

         

 

 

 

        sqlcmd="SELECT * FROM Win32_Service where name ='"&serv2&"'"

        

   

 

             

        

      Set sercol= objWMIService.ExecQuery(sqlcmd)

        

       

      

      For Each objser in sercol

 

               

         

               st9=objser.status

   

   

     Next

 

         test9=st9

       

 

    end function

 

 

 

'********************************************************** Capture event log ********************************

function capevent(sname)

'on error resume next

dim msg9(99)

Set dtmStartDate = CreateObject("WbemScripting.SWbemDateTime")

Set dtmEndDate = CreateObject("WbemScripting.SWbemDateTime")

 

dtmEndDate.SetVarDate Date, True

dtmStartDate.SetVarDate DateToCheck, True

 

 

sq="Select * from Win32_NTLogEvent Where Logfile = 'Application' and Type='Error'"

ii=0

desc=""

Set colLoggedEvents = oWMIService.ExecQuery(sq)

 

For Each objEvent in colLoggedEvents

 

ii=ii+1

if ii<=4 then

t=objEvent.TimeWritten

msg9(ii)= left(t,12)&" ECode " & objEvent.EventCode & " Message: " & objEvent.Message & "!"&desc

 

end if

next

 

capevent= "<br>"&msg9(1)&" <br> "&msg9(2)&" <br> "&msg9(3)&" <br> "&msg9(4)

end function

 

 

 

'******************************************************************************** User status ****************************************8

function sinfo( strComputer)

'on error resume next

 

 

 

 

 

Set colComputer = objWMIService.ExecQuery ("Select * from Win32_ComputerSystem")

ucount=0

 

For Each objItem in colcomputer

 

'msgbox ucount

sname=objItem.Name

     mfd=left(objItem.Manufacturer,6)

               

     mname= left(objItem.Model,6)

     'ram1=left(((objItem.TotalPhysicalMemory/1024)/1024/1024),7)

     ram1= Round((objItem.TotalPhysicalMemory/1073741824), 2)

   

     dom1=objItem.Domain

    

 

 

if not isnull(objItem.UserName) then

ucount1=ucount+1

userstatus= objItem.UserName

 

end if

 

Next

 

 

 

 

 

 

ln1= sname& "," &mfd &" ,"&ram1&" ,"&dom1

sinfo=ln1

 

end function

 

 

 

'******************************************************************************** User status ****************************************8

function osinfo( strComputer)

'on error resume next

 

 

 

 

 

 

 

Set colComputer = objWMIService.ExecQuery ("Select * from Win32_OperatingSystem")

 

 

 

 

 

 

ucount=0

 

For Each objItem in colcomputer

 

'msgbox ucount

osname=objItem.Caption

     

     dBottup= objItem.LastBootUpTime

                spack1=objItem.ServicePackMajorVersion

                'spack2=objItem.ServicePackMinorVersion

 

dtmLastBootupTime = WMIDateStringToDate(dBottup)

 

     dtmSystemUptime = DateDiff("n", dtmLastBootUpTime, Now)

 

    utime="Uptime in minutes -"&dtmSystemUptime

    

 

 

 

 

 

Next

 

ln1= osname&" ,"&spack1&", "&utime

 

 

 

osinfo=ln1

 

end function

 

Function WMIDateStringToDate(dtmStart)

 

WMIDateStringToDate = CDate(Mid(dtmStart, 5, 2) & "/" & Mid(dtmStart, 7, 2) & "/" & Left(dtmStart, 4) & " " & Mid (dtmStart, 9, 2) & ":" & Mid(dtmStart, 11, 2) & ":" & Mid(dtmStart, 13, 2))

 

End Function

 

 

 

Function top3memory(strComputer)

 

n = 3

 

 

Dim usage1(9999)

Dim name1(9999)

Dim size

Dim finalMes

 

 

 

 

 

 

Set colObjects = objWMIService.ExecQuery ("Select * From Win32_Process")

 

 

 

ln1=""

 

 

 

For Each Item In colObjects

    size = size + 1

    usage1(size) = Item.WorkingSetSize

    name1(size) = Item.name

Next

 

For i = 1 To size

    For j = i + 1 To size

        If (Int(usage1(i)) < Int(usage1(j))) Then

            temp1 = usage1(j)

            usage1(j) = usage1(i)

            usage1(i) = temp1

            temp2 = name1(j)

            name1(j) = name1(i)

            name1(i) = temp2

        End If

    Next

Next

 

 

For i = 1 To n

   ln1 = ln1 + name1(i) + " " + CStr((usage1(i) / 1024)/1024)  + "MB" + " | "

               

Next

 

top3memory=ts+"| "+ln1

l9=ts+"| "+ln1

 

end function

 

'******************************************************************************** User status ****************************************8

 

 

function getcpu(strComputer)

 

  

 

 

Set colItems = objWMIService.ExecQuery("SELECT * FROM Win32_PerfFormattedData_PerfOS_Processor WHERE Name = '_Total'")

For Each objItem in colItems

    

    ln1= objItem.PercentProcessorTime

 

 

Next

getcpu=ln1

 

end function

 

 

function getmemory(strComputer)

 

 

gb=1024*1024*1024

 

Set colItems = objWMIService.ExecQuery("Select * from Win32_PerfFormattedData_PerfOS_Memory")

For Each objItem in colItems

    

   ln1= ln1+objItem.PercentCommittedBytesInUse

   

 

 

Next

 

ln=ln1/gb

getmemory=left(ln,5)

 

end function

 

 

 

'****************************************************** ServiceStatus ***********************************

    function servstatus(cname,serv2)

    'on error resume next

 

 

 

 

 

 

        sqlcmd="SELECT * FROM Win32_Service where name ='"&serv2&"'"

        

       

 

              'msgbox cname &" "&sqlcmd

        

      Set sercol= objWMIService.ExecQuery(sqlcmd)

        

       

      

      For Each objser in sercol

 

               

         

               st9=objser.status

   

                'msgbox st9

   

     Next

 

 

        servstatus=st9

        

 

    end function

 

 

 

function qfestatus(cname,hfix2)

 

 

    

 

 

strWMIforesp = "Select * from Win32_QuickFixEngineering where HotFixID = 'Q" & hfix2 &"' OR HotFixID = '" & hfix2 & "'"

 

 

 

    Set colQuickFixes = objWMIService.ExecQuery (strWMIforesp)

    if err.number <> 0 Then    'if an error occurs

        CheckParticularHotfix = "Unable to get WMI hotfix info"

    else 'Error number 0 meaning no error occured 

        tal = colQuickFixes.count

        if tal > 0 then

            Hotfixstatus = True    'HF installed

        else 

            Hotfixstatus = False    'HF not installed

        end If

    end if

 

 

 

 

        qfestatus=Hotfixstatus

 

 

 

 

 

end function

 

'********************************** Process Count************************

 

    function processcount(cname, pname)

    'on error resume next

 

    count=0

 

 

 

 

 

 

    Set colProcess = objWMIService.ExecQuery _

    ("Select * from Win32_Process")

 

  

 

    For Each objProcess in colProcess

 

    if ucase(objProcess.Name)=ucase(pname) then

    count=count+1

  

 

 

 

 

 

    end if

 

 

    Next

 

    processcount=pname&"|"&count

   

    end function

 

 

'****************************************************** ServiceStatus ***********************************

    function servauto(cname)

    'on error resume next

 

 

 

 

        sqlcmd="SELECT * FROM Win32_Service"

        

       

 

               'msgbox cname &" "&sqlcmd

        

      Set sercol= objWMIService.ExecQuery(sqlcmd)

        

       

      

      For Each objService in sercol

 

 

                If objService.StartMode = "Auto" and objService.State = "Stopped" Then

                                               

                                                st9=st9&" | "&objService.Name

                                                

 

                Else

                End If

        

              

   

           

 

                               

   

     Next

 

 

        servauto=st9

        

 

    end function

 

 

function run(cname, strCommand)

 

    'on error resume next

 

 

 

 

 

 

 

 

   

 

 

 

 

    'set Connect = GetObject(objSWbemServices.ExecQuery("Select * from Win32_Process"))

 

    Set objStartup = objSWbemServices.Get("Win32_ProcessStartup")

    Set objConfig = objStartup.SpawnInstance_

    objConfig.ShowWindow = SW_NORMAL

 

    ' Create Notepad process

    Set objProcess = objSWbemServices.Get("Win32_Process")

    intReturn = objProcess.Create _

        (strCommand, Null, objConfig, intProcessID)

    If intReturn <> 0 Then

         errdesc =cname&" Process could not be created." & _

            vbNewLine & "Command line: " & strCommand & _

            vbNewLine & "Return value: " & intReturn

    writefile file9,errdesc

 

 

 

    Else

        errdesc = cname&"Cmd: " & strCommand & " PID: " & intProcessID

     writefile file9,errdesc

 

    End If

 

 

 

    run=intProcessID

 

 

 

    end function

 

 

 

function mconnect(zz9)

on error resume next

 

 

if security9 =0 then

 

Set objWMIService = GetObject("winmgmts:{impersonationLevel=impersonate}!\\" & zz9 & "\root\cimv2")     

 

 

 

end if

 

if security9 =1 then

 

 

     set objWMIService = objswbemlocator.ConnectServer( _

                                               zz9, _

                                               "root\cimv2", _

                                               struser, _

                                               strp, _

                                             MS9)

  

 

end if

 

 

 

                

   

                

 

 

 

end function

 

 

'******************************************** mask ***********************************

 

'******************************************** mask ***********************************

Function GetPassword( myPrompt )

 

    ' Create an IE object

    Set objIE = CreateObject( "InternetExplorer.Application" )

    ' specify some of the IE window's settings

    objIE.Navigate "about:blank"

    objIE.Document.Title = "B-eXpert Tool"

    objIE.ToolBar        = False

    objIE.Resizable      = False

    objIE.StatusBar      = False

    

    objIE.Width          = 360

    objIE.Height         = 250

 

    ' Center the dialog window on the screen

  

    ' Wait till IE is ready

    Do While objIE.Busy

        WScript.Sleep 200

    Loop

    ' Insert the HTML code to prompt for a password

    objIE.Document.Body.InnerHTML = "<body scroll=""no"" style=""overflow: hidden""><table width=""345"" border=""1"" fontcolor=""#FFFFFF"" bgcolor=""#1b0249""><DIV ALIGN=""center""><P>" & myPrompt _

                                  & "</P>" & vbCrLf _

                                                                & "<tr><th height=""34""><font color=""white"">Host Name <INPUT TYPE=""Text"" SIZE=""20"" " _

                                                                & "ID=""SName""></th><td>" & vbCrLf _

                                  & "<tr><th height=""33""><font color=""white"">Login Name <INPUT TYPE=""Text""  SIZE=""20"" " _

                                  & "ID=""UserName"" Value="&struser1&"></th><td>" & vbCrLf _

                                  & "<tr><th height=""33""><font color=""white"">Password <INPUT TYPE=""password"" SIZE=""20"" " _

                                  & "ID=""Password"" ></th><td>" & vbCrLf _

                                  & "<P><INPUT TYPE=""hidden"" ID=""OK"" "_

                                  & "NAME=""OK"" VALUE=""0"">" _

                                  & "<tr><th height=""33"" colspan=""2""><center><INPUT TYPE=""submit"" VALUE="" OK "" " _

                                  & "OnClick=""VBScript:OK.Value=1""></center></DIV></th><td>"

 

 

    ' Make the window visible

    objIE.Visible = True

    ' Wait till the OK button has been clicked

    'On Error Resume Next

    Do While objIE.Document.All.OK.Value = 0

        WScript.Sleep 200

 

        If Err Then    'user clicked red X (or alt-F4) to close IE window

            IELogin = Array( "", "" )

            objIE.Quit

            Set objIE = Nothing

            Exit Function

        End if

    Loop

    On Error Goto 0

    ' Read the password from the dialog window

      if objIE.Document.All.SName.Value<>"" and objIE.Document.All.UserName.Value <>"" then

 

               

 

 

    GetPassword = objIE.Document.All.SName.Value &"+"&objIE.Document.All.UserName.Value &"+"& objIE.Document.All.Password.Value

 

         else

 

      GetPassword=""

    

 

    end if

 

    ' Close and release the object

    objIE.Quit

    Set objIE = Nothing

End Function