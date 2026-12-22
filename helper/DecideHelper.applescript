-- DecideHelper: called from Excel VBA via AppleScriptTask.
-- Posts a JSON body to the local Decider for Mac API (loopback only).
-- The URL is hard-coded on purpose; the body is passed via "quoted form of".
-- Refuses any body that does not start with "{" and uses --data-raw so a leading
-- "@" can never be read as a file path by curl. -q ignores ~/.curlrc.

on decideCall(jsonBody)
	try
		if jsonBody does not start with "{" then return "CURLERR:bad body"
		set cmd to "/usr/bin/curl -q -sS --noproxy '*' --max-time 30 -X POST http://127.0.0.1:8080/v1/decisions -H 'Content-Type: application/json' --data-raw " & quoted form of jsonBody
		return do shell script cmd
	on error errMsg
		return "CURLERR:" & errMsg
	end try
end decideCall
