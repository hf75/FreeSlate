using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

static partial class ProjectLibrary
{
    static partial void AddProjects(VbaLibrary l)
    {
        l.Add(EditorObject.Described, ProjectsObject.Described, ProjectObject.Described, ComponentsObject.Described, ComponentObject.Described, CodeModuleObject.Described, CodePaneObject.Described, CodePanesObject.Described);
        l.Add(EditorWindowsObject.Described, EditorWindowObject.Described, ComponentPropertiesObject.Described, ComponentPropertyObject.Described, ReferencesObject.Described, ReferenceObject.Described);
        l.Refuses("AddIn, Addins, Application, CommandBarEvents, Component, Components, Events, LinkedWindows, ProjectTemplate, ReferencesEvents, SelectedComponents", "is for programs that extend the editor");
    }
}
