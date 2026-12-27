# The guard tests read the source files of the work tree. They do not read the run output that the app and the tests leave
# there (Q-305): the Logs, Reports and TestResults folders, the *.local.* files and the saved state and preferences of the app.
# The app writes no source file in these places.

filter Select-SourceFile {
    param([Parameter(Mandatory)][string]$Root)
    $strRelative = $_.FullName.Substring($Root.TrimEnd('\', '/').Length + 1)
    if ($strRelative -notmatch '^(Logs|Reports|TestResults)[\\/]|\.local\.[^\\/]*$|\.(prefs|windowstate)\.json$|(^|[\\/])(AppPackager\.[^\\/]*|packager-preferences|citrix-workspace-switches|teamviewer-host-config)\.json(\.bak|\.corrupt-[^\\/]*)?$') { $_ }
}
