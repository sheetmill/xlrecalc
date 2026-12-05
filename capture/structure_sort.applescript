-- Open a workbook (argument 1), sort the range given (argument 3, on the sheet named by argument
-- 2) by its first column, ascending, its first row a header, save it as an .xlsx workbook under
-- another name (argument 4) and close it. Non-interactive: alerts are off while it runs and
-- restored on every exit path. Refuses to run if a workbook of either name is open.
on run argv
	set xlPath to item 1 of argv
	set xlSheet to item 2 of argv
	set xlRange to item 3 of argv
	set xlCopy to item 4 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			set xlR to range xlRange of worksheet xlSheet of xlWb
			sort xlR key1 (cell 1 of xlR) order1 sort ascending header header yes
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
	return "saved"
end run
