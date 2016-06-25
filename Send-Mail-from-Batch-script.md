This has two part.
1. the batch master script where you want to have mail trigger need to be sent.
2. Vbs script to send an email


**********
   PART 1
**********

Vbs Script can save this as "Sendmail.vbs"

'************************START MAIL TRIGGER ************************
'************************New Sendmail script is created************************
Dim strHTML,objEmail,From,Subject,Attachment,host,Too

on Error Resume Next
host = "" '************************************************HERE YOU HAVE TO GIVE YOUR HOST NAME

'************************You can call with attachment or without attachments*************************************
if WScript.Arguments.Count >= 5 then
    
	strHTML = Wscript.Arguments(0)
	From = Wscript.Arguments(1)
	Too = Wscript.Arguments(2)
	Subject = Wscript.Arguments(3)
	Attachment = Wscript.Arguments(4)

Else

	strHTML = Wscript.Arguments(0)
	From = Wscript.Arguments(1)
	Too = Wscript.Arguments(2)
	Subject = Wscript.Arguments(3)

end if

'************************Create and send mail object*************************************
Set objEmail = CreateObject("CDO.Message")
objEmail.From = From
objEmail.To = Too
objEmail.Subject = Subject 
objEmail.HTMLBody  = strHTML  
objEmail.Configuration.Fields.Item _
    ("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
objEmail.Configuration.Fields.Item _
    ("http://schemas.microsoft.com/cdo/configuration/smtpserver") = _
        host
objEmail.Configuration.Fields.Item _
    ("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = 25
objEmail.Configuration.Fields.Update
If len(Attachment) <> 0 then
objEmail.AddAttachment Attachment 
End If
objEmail.Send



'************************Error handler section*************************************

If Err.Number <> 0 Then  
WScript.Quit 10
End If
'************************END TRIGGER ************************

**********
   PART 2
**********

to call the vbs from the batch script

"c:\windows\system32\cscript.exe" "D:\sendmail.vbs" "message in HTML tags" "From address" "To address seperated by ';' " "Subject of email" 