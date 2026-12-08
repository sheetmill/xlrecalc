-- Open a workbook (argument 1), make each sort the later arguments give, then save it as an .xlsx
-- workbook under another name (argument 2) and close it. Each sort is one argument of fields
-- separated by "|": sheet, range, key 1 (a cell), order 1 ("ascending" or "descending"), key 2
-- (or "-"), order 2, header ("yes" or "no"), match case ("true" or "false"), orientation ("rows"
-- to sort top to bottom, "columns" left to right), custom order (an integer, 1 for none).
-- Non-interactive: alerts are off while it runs and restored on every exit path. Refuses to run
-- if a workbook of either name is open.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			repeat with k from 3 to count of argv
				set AppleScript's text item delimiters to "|"
				set f to text items of (item k of argv)
				set AppleScript's text item delimiters to ""
				set ws to worksheet (item 1 of f) of xlWb
				set r to range (item 2 of f) of ws
				if item 4 of f is "descending" then
					set o1 to sort descending
				else
					set o1 to sort ascending
				end if
				if item 6 of f is "descending" then
					set o2 to sort descending
				else
					set o2 to sort ascending
				end if
				if item 7 of f is "yes" then
					set h to header yes
				else
					set h to header no
				end if
				set mc to (item 8 of f is "true")
				if item 9 of f is "columns" then
					set orient to sort rows
				else
					set orient to sort columns
				end if
				set customIndex to (item 10 of f) as integer
				if item 5 of f is "-" then
					sort r key1 (range (item 3 of f) of ws) order1 o1 header h order custom customIndex match case mc orientation orient
				else
					sort r key1 (range (item 3 of f) of ws) order1 o1 key2 (range (item 5 of f) of ws) order2 o2 header h order custom customIndex match case mc orientation orient
				end if
			end repeat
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
