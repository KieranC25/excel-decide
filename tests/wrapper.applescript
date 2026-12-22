on run argv
	set h to load script POSIX file (item 1 of argv)
	return h's decideCall(item 2 of argv)
end run
