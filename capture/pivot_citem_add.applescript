-- Open a workbook holding pivot table 1 on sheet "Pivot" (argument 1, a path inside Excel's
-- container), add calculated items to it (arguments 4 on, in threes: field, name, formula), save a
-- copy (argument 2), refresh the table, save another (argument 3) and close it without saving.
-- Non-interactive: alerts are off while it runs and restored on every exit path. Opens only the
-- workbook it is given and refuses to run if a workbook of that name is already open.
--
-- Output: "ok", or "error at <step>".
on run argv
	set srcPath to item 1 of argv
	set madePath to item 2 of argv
	set againPath to item 3 of argv
	set srcName to do shell script "basename " & quoted form of srcPath
	set madeName to do shell script "basename " & quoted form of madePath
	set againName to do shell script "basename " & quoted form of againPath
	tell application "Microsoft Excel"
		repeat with wbOpen in workbooks
			if name of wbOpen is in {srcName, madeName, againName} then return "error: a workbook of that name is open"
		end repeat
		set display alerts to false
		set stepName to "open"
		try
			open workbook workbook file name srcPath
			set wb to workbook srcName
			set pt to pivot table 1 of worksheet "Pivot" of wb
			repeat with k from 4 to (count of argv) by 3
				set fieldName to item k of argv
				set itemName to item (k + 1) of argv
				set itemFormula to item (k + 2) of argv
				set stepName to "add " & itemName
				make new calculated item at pivot field fieldName of pt with properties {name:itemName, formula:itemFormula}
			end repeat
			set stepName to "save"
			save workbook as wb filename madePath file format workbook normal file format
			set stepName to "refresh"
			set wb to workbook madeName
			set pt to pivot table 1 of worksheet "Pivot" of wb
			set refreshed to refresh table pt
			set stepName to "save again"
			save workbook as wb filename againPath file format workbook normal file format
			close workbook againName saving no
			set display alerts to true
			return "ok"
		on error errMsg number errNum
			repeat with nm in {srcName, madeName, againName}
				try
					close workbook (nm as text) saving no
				end try
			end repeat
			set display alerts to true
			return "error at " & stepName & ": " & errNum & " " & errMsg
		end try
	end tell
end run
