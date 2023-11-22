# Battery Monitor

Here is the Visual Basic script...<br />
Which will monitor your battery in the background and will alert you if battery goes up / down from the defined range.

```vb
' This script is configured to monitor battery every 5 minutes and alert the user if battery goes out of range (min: 35, max: 75)

const minPercent = 35 ' minimum percentage
const maxPercent = 75 ' maximum percentage
const checkInterval = 300000 ' 5 minutes

set oLocator = CreateObject("WbemScripting.SWbemLocator")
set oServices = oLocator.ConnectServer(".","root\wmi")
set oResults = oServices.ExecQuery("select * from batteryfullchargedcapacity")
for each oResult in oResults
   iFull = oResult.FullChargedCapacity
next

while (1)
  set oResults = oServices.ExecQuery("select * from batterystatus")
  for each oResult in oResults
    iRemaining = oResult.RemainingCapacity
    bCharging = oResult.Charging
  next
  iPercent = ((iRemaining / iFull) * 100) mod 100
  if bCharging and (iPercent > maxPercent) Then msgbox "Battery is charged now more than " & maxPercent & "%. Please stop charging for optimal battery life.", _
	vbOKOnly + vbExclamation + vbSystemModal
  if not bCharging and (iPercent < minPercent) Then msgbox "Battery is discharging and is below " & minPercent & "%. Please switch on charging immediately.", _
	vbOKOnly + vbInformation + vbSystemModal
  wscript.sleep checkInterval
wend
```

You can change `minPercent`, `maxPercent`, `checkInterval` variables to configure the script according to your needs ;)

**Additional perks of using this script...**<br />
- Alert box will on the top of all the windows, So... Impossible to miss 🤠
- You'll hear a sound (🔔) too with an alert 🤩

**If it works... 🎉🎉🎉<br />
Please don't forget give it a star for wider spread and better reachability of this script 😉**

Note: <br />
_Above script will work in Windows only !_
