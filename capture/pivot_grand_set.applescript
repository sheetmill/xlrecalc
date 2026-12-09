-- Open a workbook holding pivot table 1 on sheet "Pivot" (argument 1, a path inside Excel's
-- container), set its row grand (argument 3) and column grand (argument 4) to true or false, or
-- leave one as it is ("keep"), save a copy (argument 2) and close it without saving.
-- Non-interactive: alerts are off while it runs and restored on every exit path. Opens only the
-- workbook it is given and refuses to run if a workbook of that name is already open.
--
-- Output: "ok", or "error at <step>".
on run argv
	set srcPath to item 1 of argv
	set copyPath to item 2 of argv
	set rowGrand to item 3 of argv
	set columnGrand to item 4 of argv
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
			set pt to pivot table 1 of worksheet "Pivot" of wb
			set stepName to "row grand"
			if rowGrand is "true" then set row grand of pt to true
			if rowGrand is "false" then set row grand of pt to false
			set stepName to "column grand"
			if columnGrand is "true" then set column grand of pt to true
			if columnGrand is "false" then set column grand of pt to false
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
