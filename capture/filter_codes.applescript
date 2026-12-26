-- Open a workbook (argument 1, a path inside Excel's container), filter the range (argument 3) of
-- its sheets S1, S2... by one criterion each (the arguments from 4 on), save a copy (argument 2)
-- and close it without saving.
-- Non-interactive: alerts are off while it runs and restored on every exit path. Opens only the
-- workbook it is given and refuses to run if a workbook of that name is already open.
--
-- Output: "ok", or "error at <step>".
on run argv
	set srcPath to item 1 of argv
	set copyPath to item 2 of argv
	set area to item 3 of argv
	set srcName to do shell script "basename " & quoted form of srcPath
	set copyName to do shell script "basename " & quoted form of copyPath
	tell application "Microsoft Excel"
		repeat with wbOpen in workbooks
			if name of wbOpen is in {srcName, copyName} then return "error: a workbook of that name is open"
		end repeat
		set display alerts to false
		set stepName to "open"
		try
			open workbook workbook file name srcPath
			set wb to workbook srcName
			repeat with k from 4 to count of argv
				set stepName to "filter " & (k - 3)
				autofilter range (range area of worksheet ("S" & (k - 3)) of wb) field 1 criteria1 (item k of argv)
			end repeat
			set stepName to "save"
			save workbook as wb filename copyPath file format workbook normal file format
			close workbook copyName saving no
			set display alerts to true
			return "ok"
		on error errMsg number errNum
			repeat with nm in {srcName, copyName}
				try
					close workbook (nm as text) saving no
				end try
			end repeat
			set display alerts to true
			return "error at " & stepName & ": " & errNum & " " & errMsg
		end try
	end tell
end run
