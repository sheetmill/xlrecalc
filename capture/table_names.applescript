-- Open a workbook (argument 1), make one table edit through the object model, save it as an
-- .xlsx workbook under another name (argument 2) and close that copy. Non-interactive: alerts are
-- off while it runs and restored on every exit path. Touches no other open workbook, and refuses
-- to run if a workbook of either name is open.
--
-- Argument 3, the edit; arguments 4, 5 and 6, its sheet, its target and its value:
--   none          S  -     -        save the workbook unedited
--   convert       S  Tb    -        the table Tb converted to a range (ListObject.Unlist)
--   rename_table  S  Tb    Sales    the table Tb renamed (ListObject.Name)
--   set_value     S  C2    Qty      the cell's value set (Range.Value), as text Excel converts
--   clear         S  C2    -        the cell's contents cleared (Range.ClearContents)
--   set_formula   S  F4    =[@A]    the cell's formula set (Range.Formula)
--
-- Output: "saved", or "refused" with Excel's error number and message (ASCII 31 between fields)
-- when Excel will not make the edit; the copy is then not written.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set editKind to item 3 of argv
	set xlSheet to item 4 of argv
	set xlTarget to item 5 of argv
	set xlValue to item 6 of argv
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
				set xlWs to worksheet xlSheet of xlWb
				if editKind is "convert" or editKind is "rename_table" then
					set xlTable to missing value
					repeat with xlIndex from 1 to (count of list objects of xlWs)
						if (name of list object xlIndex of xlWs) is xlTarget then
							set xlTable to list object xlIndex of xlWs
						end if
					end repeat
					if xlTable is missing value then error "no table " & xlTarget number -1
					if editKind is "convert" then
						convert to range xlTable
					else
						set name of xlTable to xlValue
					end if
				else if editKind is "set_value" then
					set value of range xlTarget of xlWs to xlValue
				else if editKind is "clear" then
					clear contents range xlTarget of xlWs
				else if editKind is "set_formula" then
					set formula of range xlTarget of xlWs to xlValue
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
