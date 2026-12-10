-- Open a workbook holding pivot table 1 on sheet "Pivot" (argument 1, a path inside Excel's
-- container), take the steps named by arguments 4 and on, save a copy (argument 2), refresh the
-- table, save another (argument 3) and close it without saving.
-- A step: "refresh"; "hide=Region", "rows=Region", "columns=Region" or "filters=Region", a field's
-- orientation; "drop=Sum of Amount", a value field taken off; "add=Amount", one of its numbers added,
-- a Sum (Excel for Mac stops working at `add data field`).
-- Non-interactive: alerts are off while it runs and restored on every exit path. Opens only the
-- workbook it is given and refuses to run if a workbook of that name is already open.
--
-- Output: "ok", or "error at <step>".
on splitText(t, d)
	set old to AppleScript's text item delimiters
	set AppleScript's text item delimiters to d
	set parts to text items of t
	set AppleScript's text item delimiters to old
	return parts
end splitText

on run argv
	set srcPath to item 1 of argv
	set movedPath to item 2 of argv
	set againPath to item 3 of argv
	set openNames to {}
	repeat with p in {srcPath, movedPath, againPath}
		set end of openNames to (do shell script "basename " & quoted form of (p as text))
	end repeat
	tell application "Microsoft Excel"
		repeat with wbOpen in workbooks
			if name of wbOpen is in openNames then return "error: a workbook of that name is open"
		end repeat
		set display alerts to false
		set stepName to "open"
		try
			open workbook workbook file name srcPath
			set wb to workbook (item 1 of openNames)
			set pt to pivot table 1 of worksheet "Pivot" of wb
			repeat with k from 4 to (count of argv)
				set stepName to item k of argv
				set parts to my splitText(stepName, "=")
				set what to item 1 of parts
				if what is "refresh" then
					set refreshed to refresh table pt
				else if what is "add" then
					set pivot field orientation of pivot field (item 2 of parts) of pt to orient as data field
				else if what is "drop" then
					set pivot field orientation of data field (item 2 of parts) of pt to orient as hidden
				else
					set pf to pivot field (item 2 of parts) of pt
					if what is "hide" then set pivot field orientation of pf to orient as hidden
					if what is "rows" then set pivot field orientation of pf to orient as row field
					if what is "columns" then set pivot field orientation of pf to orient as column field
					if what is "filters" then set pivot field orientation of pf to orient as page field
				end if
			end repeat
			set stepName to "save moved"
			save workbook as wb filename movedPath file format workbook normal file format
			set wb to workbook (item 2 of openNames)
			set pt to pivot table 1 of worksheet "Pivot" of wb
			set stepName to "refresh"
			set refreshed to refresh table pt
			set stepName to "save again"
			save workbook as wb filename againPath file format workbook normal file format
			close workbook (item 3 of openNames) saving no
			set display alerts to true
			return "ok"
		on error errMsg number errNum
			repeat with nm in openNames
				try
					close workbook (nm as text) saving no
				end try
			end repeat
			set display alerts to true
			return "error at " & stepName & ": " & errNum & " " & errMsg
		end try
	end tell
end run
