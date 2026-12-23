namespace FreeSlate.Vba.Library;

/// <summary>"Microsoft Scripting Runtime": Dictionary, and files as objects.</summary>
static class ScriptingLibrary
{
    public static readonly VbaLibrary Library = new("Scripting", l =>
    {
        l.Add(DictionaryObject.Described, FileSystemObject.Described, DrivesObject.Described, DriveObject.Described, FileObject.Described, FolderObject.Described, FileListObject.Described, FolderListObject.Described, TextStreamObject.Described);
        l.Enum("CompareMethod", "BinaryCompare = 0, TextCompare = 1, DatabaseCompare = 2");
        l.Enum("IOMode", "ForReading = 1, ForWriting = 2, ForAppending = 8");
        l.Enum("Tristate", "TristateTrue = -1, TristateFalse = 0, TristateUseDefault = -2, TristateMixed = -2");
        l.Enum("FileAttribute", "Normal = 0, ReadOnly = 1, Hidden = 2, System = 4, Volume = 8, Directory = 16, Archive = 32, Alias = 1024, Compressed = 2048");
        l.Enum("DriveTypeConst", "UnknownType = 0, Removable = 1, Fixed = 2, Remote = 3, CDRom = 4, RamDisk = 5");
        l.Enum("SpecialFolderConst", "WindowsFolder = 0, SystemFolder = 1, TemporaryFolder = 2");
        l.Enum("StandardStreamTypes", "StdIn = 0, StdOut = 1, StdErr = 2");
    }, "Microsoft Scripting Runtime");
}
