using System.Buffers.Binary;
using FreeSlate.Opc;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

// Who may see and change a project in Office's editor.
public sealed partial class VbaProject
{
    /// <summary>Who protected the project: the user, the program the file belongs to, the editor itself.</summary>
    const uint ByEditor = 4;

    Protected protection = new(0, "00", true);

    /// <param name="State">Who protected it, as bits.</param>
    /// <param name="Password">What the file keeps of the password, in hexadecimal: a zero for none.</param>
    /// <param name="Visible">Whether the editor shows it.</param>
    internal sealed record Protected(uint State, string Password, bool Visible);

    /// <summary>
    /// Whether Office's editor shows the project's code only to someone who knows its password ("Lock project for viewing"). The file
    /// does not hide it: <see cref="VbaModule.Code"/> gives it, and the macros run.
    /// </summary>
    public bool IsLocked => !protection.Visible;

    /// <summary>Whether the project has a password, which the editor asks for before it shows the project's properties, and its code where it is locked.</summary>
    public bool HasPassword => protection.Password != "00";

    /// <summary>Whether a password is the project's (capitals count). Where it has none only the empty one is.</summary>
    public bool CheckPassword(string password)
    {
        ArgumentNullException.ThrowIfNull(password);
        return HasPassword ? VbaSecret.Fits(Convert.FromHexString(protection.Password), password, VbaDirectory.TextOf(codePage)) : password.Length == 0;
    }

    /// <summary>Gives the project a password.</summary>
    /// <param name="password">The password; signs the project's code page does not know count as question marks.</param>
    /// <param name="locked">Whether the editor asks for it already before it shows the code.</param>
    /// <exception cref="InvalidOperationException">The project has one already: take that off first.</exception>
    public void Protect(string password, bool locked = true)
    {
        ArgumentException.ThrowIfNullOrEmpty(password);
        if (HasPassword || IsLocked)
            throw new InvalidOperationException("The project is protected already.");
        protection = new Protected(protection.State | ByEditor, Convert.ToHexString(VbaSecret.Hash(password, VbaDirectory.TextOf(codePage))), !locked);
        id = VbaSecret.Nobody;
    }

    /// <summary>Takes the project's password off, so that the editor shows it to everyone.</summary>
    /// <exception cref="PasswordException">The password is not the project's.</exception>
    public void Unprotect(string password)
    {
        if (!HasPassword && !IsLocked)
            return;
        if (!CheckPassword(password))
            throw password.Length == 0 ? new PasswordException("The project needs a password.") : new PasswordException("The password is not the project's.", wrongPassword: true);
        protection = new Protected(0, "00", true);
        if (id == VbaSecret.Nobody)
            id = System.Guid.NewGuid().ToString("B").ToUpperInvariant();
    }

    void TakeProtection(VbaText text)
    {
        var (state, password, visible) = (VbaSecret.Show(text.Protection), VbaSecret.Show(text.Password), VbaSecret.Show(text.Visible));
        protection = new Protected(state is { Length: 4 } ? BinaryPrimitives.ReadUInt32LittleEndian(state) : 0, password is { Length: > 0 } ? Convert.ToHexString(password) : "00", visible is not [0]);
    }

    /// <summary>The hidden fields of the project's text: as they were where neither what they say nor the identifier they are bound to changed.</summary>
    void PutProtection(VbaText text)
    {
        if (origin?.Kept is { } kept && kept.Protection == protection && kept.Texts.Id == id)
        {
            (text.Protection, text.Password, text.Visible) = (origin.Text.Protection, origin.Text.Password, origin.Text.Visible);
            return;
        }
        var state = new byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(state, protection.State);
        (text.Protection, text.Password, text.Visible) =
            (VbaSecret.Hide(id, state), VbaSecret.Hide(id, Convert.FromHexString(protection.Password)), VbaSecret.Hide(id, [protection.Visible ? (byte)0xFF : (byte)0]));
    }
}
