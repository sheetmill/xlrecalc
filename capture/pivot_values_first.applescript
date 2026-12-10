-- Open a workbook holding pivot table 1 on sheet "Pivot" (argument 1, a path inside Excel's
-- container), refresh it first if argument 4 is "yes", move its values field to the axis of
-- argument 5 ("rows", "columns", or "keep" to leave it) at the place of argument 6, set the
-- subtotals by function of each further argument ("Region=sum,count"), save a copy (argument 2),
-- refresh the table, save another (argument 3) and close it without saving.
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

-- The subtotal's number, as Subtotals takes it: the dictionary's names for max and min give -50.
on setSubtotal(pf, fn)
	set names to {"automatic", "sum", "count", "average", "max", "min", "product", "count_nums", "stdev", "stdevp", "var", "varp"}
	repeat with k from 2 to 12
		if item k of names is fn then
			tell application "Microsoft Excel" to set subtotals pf subtotal index k value true
		end if
	end repeat
end setSubtotal

on run argv
	set srcPath to item 1 of argv
	set laidPath to item 2 of argv
	set againPath to item 3 of argv
	set refreshFirst to item 4 of argv
	set valuesAxis to item 5 of argv
	set valuesPlace to (item 6 of argv) as integer
	set openNames to {}
	repeat with p in {srcPath, laidPath, againPath}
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
			if refreshFirst is "yes" then
				set stepName to "refresh first"
				set refreshed to refresh table pt
			end if
			if valuesAxis is not "keep" then
				set stepName to "values field"
				set vf to data pivot field of pt
				if valuesAxis is "rows" then set pivot field orientation of vf to orient as row field
				if valuesAxis is "columns" then set pivot field orientation of vf to orient as column field
				set position of vf to valuesPlace
			end if
			repeat with k from 7 to (count of argv)
				set parts to my splitText(item k of argv, "=")
				set stepName to "subtotals of " & (item 1 of parts)
				set pf to pivot field (item 1 of parts) of pt
				repeat with fn in my splitText(item 2 of parts, ",")
					my setSubtotal(pf, fn as text)
				end repeat
			end repeat
			set stepName to "save laid"
			save workbook as wb filename laidPath file format workbook normal file format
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
