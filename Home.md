
GetPassword("Hello ")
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

    objIE.Document.Body.InnerHTML = "<body scroll=""no"" style=""overflow: hidden""><table width=""345"" border=""1"" fontcolor=""#FFFFFF"" bgcolor=""#1b0249""><DIV ALIGN=""center""><P>" & myPrompt & "</P>" & vbCrLf & "<tr><th height=""34""><font color=""white"">Host Name <INPUT TYPE=""Text"" SIZE=""20"" " & "ID=""SName""></th><td>" & vbCrLf _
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