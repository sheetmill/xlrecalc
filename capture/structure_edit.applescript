-- Open a workbook (argument 1), make one structural edit, save it as an .xlsx workbook under
-- another name (argument 2) and close that copy. Non-interactive: alerts are off while it runs
-- and restored on every exit path. Touches no other open workbook, and refuses to run if a
-- workbook of either name is open.
--
-- Argument 3, the edit; arguments 4 and 5, its sheet and its target:
--   none                      save the workbook unedited
--   insert_down  S  7:7       Range.Insert, shifting cells down (rows, or cells of a range)
--   insert_right S  E:E       Range.Insert, shifting cells right (columns, or cells of a range)
--   delete_up    S  7:7       Range.Delete, shifting cells up
--   delete_left  S  E:E       Range.Delete, shifting cells left
--   rename       S  NewName   Worksheet.Name
--   delete_sheet S  -         Worksheet.Delete
--
-- Output: "saved", or "refused" with Excel's error number and message (ASCII 31 between fields)
-- when Excel will not make the edit; the copy is then not written.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set editKind to item 3 of argv
	set xlSheet to item 4 of argv
	set xlTarget to item 5 of argv
	set US to ASCII character 31
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
		try
			try
				if editKind is "insert_down" then
					insert into range (range xlTarget of worksheet xlSheet of xlWb) shift shift down
				else if editKind is "insert_right" then
					insert into range (range xlTarget of worksheet xlSheet of xlWb) shift shift to right
				else if editKind is "delete_up" then
					delete range (range xlTarget of worksheet xlSheet of xlWb) shift shift up
				else if editKind is "delete_left" then
					delete range (range xlTarget of worksheet xlSheet of xlWb) shift shift to left
				else if editKind is "rename" then
					set name of worksheet xlSheet of xlWb to xlTarget
				else if editKind is "delete_sheet" then
					delete worksheet xlSheet of xlWb
				else if editKind is not "none" then
					error "unknown edit: " & editKind number -1
				end if
			on error errMsg number errNum
				if errNum is -1 then error errMsg number errNum
				close xlWb saving no
				set display alerts to true
				return "refused" & US & errNum & US & errMsg
			end try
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
