-- Open capture pivot_blank's built workbook (argument 1, a path inside Excel's container), make
-- the probe's edits on sheet "Data" (A2 and D3 set to ="", A3 to w, D4 cleared), refresh every
-- pivot table of sheet "Out", save a copy (argument 2) and close it without saving.
-- Non-interactive: alerts are off while it runs and restored on every exit path. Opens only the
-- workbook it is given and refuses to run if a workbook of that name is already open.
--
-- Output: "ok", how many pivot tables were refreshed, the edited cells' formulas and each
-- table's name, refresh result and range; or "error at <step>".
on run argv
	set srcPath to item 1 of argv
	set copyPath to item 2 of argv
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
			set dataSheet to worksheet "Data" of wb
			set stepName to "edit"
			set formula of range "A2" of dataSheet to "=\"\""
			set value of range "A3" of dataSheet to "w"
			set formula of range "D3" of dataSheet to "=\"\""
			clear contents range "D4" of dataSheet
			set report to ""
			repeat with addr in {"A2", "A3", "D3", "D4"}
				set report to report & " " & addr & "=" & (formula of range (addr as text) of dataSheet)
			end repeat
			set stepName to "refresh"
			set outSheet to worksheet "Out" of wb
			set n to count of pivot tables of outSheet
			repeat with i from 1 to n
				set pt to pivot table i of outSheet
				set refreshed to refresh table pt
				set report to report & " " & (name of pt) & ":" & refreshed & ":" & (get address (table range2 of pt))
			end repeat
			set stepName to "save"
			save workbook as wb filename copyPath file format workbook normal file format
			close workbook copyName saving no
			set display alerts to true
			return "ok " & n & report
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
