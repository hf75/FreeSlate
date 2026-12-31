namespace XlsxCheck.Checks;

/// <summary>What the stripes of <see cref="OdfPaintSteps"/> are compared with.</summary>
public sealed partial class OdfPaintSteps
{
    /// <summary>
    /// Case by case the colors LibreOffice 26.8 prints on the ways over the pages: page by page behind upright lines, way by way behind semicolons.
    /// </summary>
    const string Printed = """
        A table's first and last line on its pages, collapsing = ff0000 10.01-11.54, ff0000 66.82-68.3||0000ff 9.25-10.77, 0000ff 30.04-31.52
        Rows with a line below on their pages, collapsing = ff0000 10.01-11.54, 00cc00 23.54-25.04, 00cc00 37.06-38.54, 00cc00 50.57-52.05, 00cc00 64.07-65.55|00cc00 10.01-11.54, 00cc00 23.54-25.04, 00cc00 37.06-38.54, 00cc00 50.57-52.05, 00cc00 64.07-65.55|00cc00 10.01-11.54, 00cc00 23.54-25.04, 00cc00 37.06-38.54, 00cc00 50.57-52.05
        Rows with a line above on their pages, collapsing = ff00ff 10.01-11.54, ff00ff 23.54-25.04, ff00ff 37.06-38.54, ff00ff 50.57-52.05|ff00ff 10.01-11.54, ff00ff 23.54-25.04, ff00ff 37.06-38.54, ff00ff 50.57-52.05|ff00ff 10.01-11.54, ff00ff 23.54-25.04, ff00ff 37.06-38.54, 0000ff 50.57-52.05
        Rows below a head on their pages, collapsing = ff0000 10.01-11.54, 00cc00 23.54-24.53, ff00ff 36.55-38.04, ff00ff 62.06-63.56|ff0000 10.01-11.54, ff00ff 23.54-25.04, ff00ff 45.06-46.55|ff0000 10.01-11.54, 00cc00 23.54-24.53, ff00ff 27.54-29.02, ff00ff 53.06-54.55, 0000ff 66.57-68.09|
        A first row of several pages, collapsing = ff0000 10.01-11.54, 00cc00 67.56-69.07|ff0000 10.01-11.54, 00cc00 43.54-45.02, 0000ff 61.07-62.59
        A row of several pages, collapsing = ff0000 10.01-11.54, ff00ff 19.52-21.02, 0000ff 65.05-66.57|ff00ff 10.01-11.54, 0000ff 67.56-69.07|ff00ff 10.01-11.54, ff0000 31.56-33.04
        A last row of several pages, collapsing = ff0000 10.01-11.54, 0000ff 67.56-69.07|0000ff 10.01-11.54, 0000ff 66.08-67.59|0000ff 10.01-11.54, 0000ff 26.06-27.54
        Rows alone on their pages, collapsing = ff0000 10.01-11.54, ff0000 66.82-68.3|0000ff 9.25-10.77, 0000ff 66.08-67.59|0000ff 10.01-11.54, 0000ff 42.06-43.54
        A table's first and last line on its pages, separating = ff0000 10.01-11.54, 0000ff 66.06-67.54|ff0000 10.01-11.54, 0000ff 64.58-66.06|ff0000 10.01-11.54, 0000ff 30.04-31.52
        Rows with a line below on their pages, separating = ff0000 10.01-11.54, 00cc00 23.52-25, 00cc00 37.02-38.5, 00cc00 50.52-52.01, 00cc00 64.03-65.55|00cc00 22.03-23.52, 00cc00 35.54-37.02, 00cc00 49.04-50.52, 00cc00 62.55-64.07, 00cc00 68.05-69.57|00cc00 18.01-19.49, 00cc00 31.52-33, 00cc00 45.02-46.5
        Rows with a line above on their pages, separating = ff00ff 10.01-11.54, ff00ff 23.54-25.04, ff00ff 37.06-38.54, ff00ff 50.57-52.05, ff00ff 64.07-65.55|ff00ff 10.01-11.54, ff00ff 19.52-21.02, ff00ff 33.04-34.52, ff00ff 46.55-48.03, ff00ff 60.05-61.53|ff00ff 10.01-11.54, ff00ff 15.52-17.04, ff00ff 29.04-30.54, 0000ff 42.52-44.01
        Rows below a head on their pages, separating = ff0000 10.01-11.54, 00cc00 23.52-24.49, ff00ff 36.55-38.04, ff00ff 62.06-63.56|ff0000 10.01-11.54, 00cc00 23.52-24.51, ff00ff 24.51-26.01, ff00ff 46.04-47.56, 0000ff 66.06-67.54|ff0000 10.01-11.54, 00cc00 23.52-24.49, ff00ff 28.55-30.04, ff00ff 54.04-55.56, 0000ff 67.56-69.07|
        A first row of several pages, separating = ff0000 10.01-11.54, 00cc00 67.56-69.07|ff0000 10.01-11.54, 00cc00 43.54-45.02, 0000ff 61.02-62.55
        A row of several pages, separating = ff0000 10.01-11.54, 00cc00 19.52-21.02, ff00ff 21.02-22.54, 0000ff 66.53-68.05|ff00ff 10.01-11.54, 0000ff 67.56-69.07|ff00ff 10.01-11.54, 0000ff 31.52-33.02, ff0000 33.02-34.52
        A last row of several pages, separating = ff0000 10.01-11.54, 0000ff 67.56-69.07|ff0000 10.01-11.54, 0000ff 66.06-67.54|ff0000 10.01-11.54, 0000ff 26.01-27.5
        Rows alone on their pages, separating = ff0000 10.01-11.54, 0000ff 66.06-67.54|ff0000 10.01-11.54, 0000ff 66.06-67.54|ff0000 10.01-11.54, 0000ff 42.02-43.54
        Which of two lines shows between rows = 0000ff 14.01-15.52, 00cc00 19.52-21.53, ff0000 25.51-27.03, ff0000 31.01-32.53, 00cc00 36.51-38.5, ff0000 42.52-44.01, 0000ff 48.03-49.51
        Lines and grounds beyond their cell = ff0000 9.04-11.03, ffff00 11.03-69.02, ff0000 69.02-71.01;ff0000 13.99-16.02, ffff00 16.02-24.02, ff0000 24.02-26.03, 0000ff 26.03-27.03, ffff00 27.03-30.46, ffff00 30.46-33.91, 0000ff 33.91-34.9, 0000ff 38.9-39.94, ffff00 39.94-43.33, ffff00 43.33-45.78, ffff00 45.78-47.9;0000ff 4.04-5.02, ffff00 9.97-89.98, 0000ff 92.99-94;0000ff 26.03-30.46, 0000ff 30.46-34.9, 0000ff 38.93-43.37, 0000ff 43.37-45.78, 0000ff 45.78-47.9;0000ff 26.06-27.03, 0000ff 33.91-34.9, 0000ff 38.93-39.94;
        Spaces at the end of lines = ffff00 10.01-23.35, ff0000 23.35-24.32, ffff00 24.32-25, ff0000 38.33-39.31;ffff00 10.01-27.62;ff0000 10.03-27.66;ffff00 10.01-10.88, ff0000 10.88-12, ffff00 12-13.65, ff0000 13.65-14.75, ffff00 14.75-15.6;ff0000 10.03-15.64, ff0000 15.64-19.2;ffff00 10.01-13.53;ff0000 10.03-13.57, ff0000 13.57-17.08;ffff00 84.39-85.28, ff0000 85.28-86.38, ffff00 86.38-88.03, ff0000 88.03-89.15, ffff00 89.15-90.02;ff0000 84.41-90.02
        Spaces at the end of lines that hang as Word's do = ;ffff00 10.01-13.53;ff0000 10.03-13.57;ffff00 10.01-10.88, ff0000 10.88-12, ffff00 12-13.65, ff0000 13.65-14.75, ffff00 14.75-15.6;ff0000 10.03-15.64;ffff00 10.01-13.53;ff0000 10.03-13.57;ffff00 84.39-85.28, ff0000 85.28-86.38, ffff00 86.38-88.03, ff0000 88.03-89.15, ffff00 89.15-90.02;ffff00 84.39-90.02
        Grounds behind letters of several sizes = 00ff00 10.01-22.18, ff0000 22.18-30.12, 00ff00 30.12-39.86, 00ff00 40.03-48.03, ff0000 48.03-60.01;00ff00 10.01-22.18, 0000ff 22.18-30.12, 00ff00 30.12-39.86, 00ff00 40.03-48.03;ff0000 13.33-21.44, ff0000 32.79-39.26, ff0000 40.03-47.94;0000ff 16.62-20.64, 0000ff 35.41-38.63, 0000ff 43.12-47.14
        """;
}
