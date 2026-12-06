-- Open a workbook (argument 1), select a range (argument 3, on the sheet named by argument 2),
-- choose a menu item (argument 4, such as "Insert>Cells" or "Edit>Delete"), as a person does, then save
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
	-- an item path "Menu>Item" or "Menu>Submenu>Item", each name matched by its start; an item not
	-- there is reported with the names the menu holds, and nothing is saved
	set AppleScript's text item delimiters to ">"
	set xlParts to text items of xlItem
	set AppleScript's text item delimiters to ""
	tell application "System Events" to tell process "Microsoft Excel"
		set mb to menu bar item xlMenu of menu bar 1
		try
			if (count of xlParts) is 2 then
				click (first menu item of menu xlMenu of mb whose name starts with xlStart)
			else
				set xlSub to (first menu item of menu xlMenu of mb whose name starts with xlStart)
				click (first menu item of menu 1 of xlSub whose name starts with (item 3 of xlParts))
			end if
		on error
			set xlNames to name of every menu item of menu xlMenu of mb
			key code 53
			tell application "Microsoft Excel" to close xlWb saving no
			set AppleScript's text item delimiters to "|"
			set xlList to xlNames as text
			set AppleScript's text item delimiters to ""
			return "refused" & (ASCII character 31) & "-1" & (ASCII character 31) & "no such item: " & xlItem & " in " & xlList
		end try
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
