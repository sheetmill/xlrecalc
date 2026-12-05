-- Open a workbook (argument 1), add a note to each cell named (the arguments between, each as
-- "Sheet!B3"), each with the text "note on <cell>", save it as an .xlsx workbook under another
-- name (the last argument) and close it. Non-interactive: alerts are off
-- while it runs and restored on every exit path. Refuses to run if a workbook of either name is open.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item -1 of argv
	set xlCells to items 2 thru -2 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			repeat with xlOne in xlCells
				set AppleScript's text item delimiters to "!"
				set xlSheet to text item 1 of (contents of xlOne)
				set xlCell to text item 2 of (contents of xlOne)
				set AppleScript's text item delimiters to ""
				add comment (range xlCell of worksheet xlSheet of xlWb) comment text ("note on " & xlCell)
			end repeat
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		on error errMsg number errNum
			set AppleScript's text item delimiters to ""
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
	return "saved"
end run
