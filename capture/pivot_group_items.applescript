-- Group items of pivot table 1 on sheet "Pivot" by hand, save a copy, refresh over new records, save another.
-- Arguments: the workbook (a path inside Excel's container); the grouped copy; the refreshed copy; the cells
-- grouped (such as "A4:A5", on "Pivot"); the range of sheet "Next" copied over sheet "Data" at A1 before the
-- refresh; "refresh" to refresh the pivot table once before grouping, or "keep"; optionally a cell of "Pivot"
-- and the text typed into it after grouping (a group's new name), or two empty arguments.
-- Non-interactive: alerts are off while it runs and restored on every exit path. Opens only the workbook it is
-- given, refuses to run if a workbook of one of the three names is already open, and closes every workbook it
-- opened without saving.
--
-- Output: "ok", or "error at <step>: <number> <message>".
on run argv
	set srcPath to item 1 of argv
	set groupedPath to item 2 of argv
	set refreshedPath to item 3 of argv
	set groupCells to item 4 of argv
	set nextRange to item 5 of argv
	set firstStep to item 6 of argv
	set renameCell to ""
	set renameText to ""
	if (count of argv) > 7 then
		set renameCell to item 7 of argv
		set renameText to item 8 of argv
	end if
	set srcName to do shell script "basename " & quoted form of srcPath
	set groupedName to do shell script "basename " & quoted form of groupedPath
	set refreshedName to do shell script "basename " & quoted form of refreshedPath
	tell application "Microsoft Excel"
		repeat with wbOpen in workbooks
			if name of wbOpen is in {srcName, groupedName, refreshedName} then return "error: a workbook of that name is open"
		end repeat
		set display alerts to false
		set stepName to "open"
		try
			open workbook workbook file name srcPath
			set wb to workbook srcName
			if firstStep is "refresh" then
				set stepName to "first refresh"
				set pt to pivot table 1 of worksheet "Pivot" of wb
				set refreshed to refresh table pt
			end if
			set stepName to "group"
			group (range groupCells of worksheet "Pivot" of wb)
			if renameCell is not "" then
				set stepName to "rename"
				set value of range renameCell of worksheet "Pivot" of wb to renameText
			end if
			set stepName to "save grouped"
			save workbook as wb filename groupedPath file format workbook normal file format
			set wb to workbook groupedName
			set stepName to "copy records"
			copy range range nextRange of worksheet "Next" of wb destination range "A1" of worksheet "Data" of wb
			set stepName to "refresh"
			set pt to pivot table 1 of worksheet "Pivot" of wb
			set refreshed to refresh table pt
			set stepName to "save refreshed"
			save workbook as wb filename refreshedPath file format workbook normal file format
			close workbook refreshedName saving no
			set display alerts to true
			return "ok"
		on error errMsg number errNum
			repeat with nm in {srcName, groupedName, refreshedName}
				try
					close workbook (nm as text) saving no
				end try
			end repeat
			set display alerts to true
			return "error at " & stepName & ": " & errNum & " " & errMsg
		end try
	end tell
end run
