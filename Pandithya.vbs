' adithya_speak.vbs
Dim msg
msg = "Adithya is panda"

' show a message box
MsgBox msg, vbOKOnly, "Announcement"

' speak the same text (requires Windows SAPI)
Dim sapi
Set sapi = CreateObject("SAPI.SpVoice")
sapi.Speak msg
Set sapi = Nothing
