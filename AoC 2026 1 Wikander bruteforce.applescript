set Svaret to 0
set Listan to {}
set AntalTraeffar to {}
set HittadeIndNummer to {}

set OldDelims to AppleScript's text item delimiters

tell application "Microsoft Word"
	set HelaTexten to content of text object of active document
end tell

set AppleScript's text item delimiters to {return}

set Listan to text items of HelaTexten

display dialog "Number of posts to process: " & (count of Listan)


repeat with i from 1 to (count of Listan)
	set end of AntalTraeffar to 0
end repeat

repeat with j from 1 to (count of Listan)
	set NummerAttKolla to (item j of Listan as number)
	
	log j
	
	if HittadeIndNummer does not contain NummerAttKolla then
		set TempAntal to 0
		repeat with k from (j) to (count of Listan)
			
			if ((item k of Listan) as number) is NummerAttKolla then
				set TempAntal to TempAntal + 1
				
			end if
			
		end repeat
		set end of HittadeIndNummer to NummerAttKolla
		set item j of AntalTraeffar to TempAntal
	end if
end repeat

set HoegstaAntal to 0
set HoegstaNummer to 0
set HoegstaPost to 0

repeat with l from 1 to (count of AntalTraeffar)
	if (item l of AntalTraeffar) is greater than HoegstaAntal then
		set HoegstaAntal to (item l of AntalTraeffar)
		set HoegstaNummer to item l of Listan
		set HoegstaPost to l
	end if
end repeat

set (item HoegstaPost of AntalTraeffar) to 0

set NaestHoegstaAntal to 0
set NaestHoegstaNummer to 0
set NaestHoegstaPost to 0

repeat with l from 1 to (count of AntalTraeffar)
	if (item l of AntalTraeffar) is greater than NaestHoegstaAntal then
		set NaestHoegstaAntal to (item l of AntalTraeffar)
		set NaestHoegstaNummer to item l of Listan
		set NaestHoegstaPost to l
	end if
end repeat

set (item NaestHoegstaPost of AntalTraeffar) to 0


set TredjeHoegstaAntal to 0
set TredjeHoegstaNummer to 0


repeat with l from 1 to (count of AntalTraeffar)
	if (item l of AntalTraeffar) is greater than TredjeHoegstaAntal then
		set TredjeHoegstaAntal to (item l of AntalTraeffar)
		set TredjeHoegstaNummer to item l of Listan
		
	end if
end repeat


set SlutResultatet to (HoegstaNummer * NaestHoegstaNummer * TredjeHoegstaNummer)

set AppleScript's text item delimiters to OldDelims

display dialog "The three numbers most represented are " & HoegstaNummer & " (" & HoegstaAntal & "), " & NaestHoegstaNummer & " (" & NaestHoegstaAntal & ") , " & TredjeHoegstaNummer & " (" & TredjeHoegstaAntal & "); " & "multiplying all three gives: " & SlutResultatet
