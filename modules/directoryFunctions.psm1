function Add-DirectoryPath([string]$directoryPath)
{
    if (-not (Test-Path -Path $directoryPath -PathType Container))
    {
        New-Item -Path $directoryPath -ItemType Directory
    }
}