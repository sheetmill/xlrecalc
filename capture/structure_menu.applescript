-- Open a workbook (argument 1), select a range (argument 3, on the sheet named by argument 2),
-- choose a menu item (argument 4, "Insert>Cells" or "Edit>Delete"), as a person does, then save
-- it as an .xlsx workbook under another name (argument 5) and close it. Inside a table these menu
-- items act at once, with no shift dialog; an alert left open is answered with Return. Excel's
-- alerts stay on while the menu acts (a person's route) and are off for the save. Refuses to run
-- if a workbook of either name is open.
on run argv
	set xlPath to item 1 of argv
	set xlSheet to item 2 of argv
	set xlRange to item 3 of argv
	set xlItem to item 4 of argv
	set xlCopy to item 5 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	set AppleScript's text item delimiters to ">"
	set xlMenu to text item 1 of xlItem
	set xlStart to text item 2 of xlItem
	set AppleScript's text item delimiters to ""
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		activate
		open workbook workbook file name xlPath
		set xlWb to workbook xlName
		activate object worksheet xlSheet of xlWb
		select range xlRange of worksheet xlSheet of xlWb
	end tell
	delay 1
	tell application "System Events" to tell process "Microsoft Excel"
		set mb to menu bar item xlMenu of menu bar 1
		click (first menu item of menu xlMenu of mb whose name starts with xlStart)
	end tell
	delay 2
	tell application "System Events" to tell process "Microsoft Excel"
		set xlAlert to (count of windows) > 1
		if xlAlert then key code 36
	end tell
	delay 1
	tell application "Microsoft Excel"
		set display alerts to false
		try
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		on error errMsg number errNum
			try
				close workbook xlName saving no
			end try
			try
				close workbook xlCopyName saving no
			end try
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	if xlAlert then return "saved" & (ASCII character 31) & "an alert answered"
	return "saved"
end run
