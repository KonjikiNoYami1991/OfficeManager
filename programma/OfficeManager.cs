// OfficeManager.exe: programma Windows che contiene l'interfaccia (Office-Manager-GUI.ps1) e il motore
// (Office-Manager.ps1). Si compila con programma\Compila.ps1, usando solo il compilatore incluso in Windows.
// Windows program holding the interface and the engine. Build it with programma\Compila.ps1: only Windows is needed.
// Nulla e' cifrato o offuscato: gli script restano leggibili tra le risorse del programma.
using System;
using System.Collections.ObjectModel;
using System.IO;
using System.Management.Automation;
using System.Management.Automation.Runspaces;
using System.Reflection;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Threading;
using System.Windows.Forms;

public static class OfficeManagerProgram
{
    private const string FolderPrefix = "OfficeManager-programma-";
    private static readonly string[] Files = { "Office-Manager.ps1", "Office-Manager-GUI.ps1", "Office-Manager.ico" };

    [STAThread]
    public static int Main(string[] args)
    {
        bool selftest = args.Length == 1 && args[0] == "--selftest";
        string folder = null;
        try
        {
            RemoveOldFolders();
            folder = ExtractFiles();
            return RunInterface(Path.Combine(folder, "Office-Manager-GUI.ps1"), selftest);
        }
        catch (Exception e)
        {
            if (selftest) { Console.WriteLine("ERRORE: " + e); }
            else { MessageBox.Show((English() ? "Office Manager did not start.\n\n" : "Office Manager non si \u00E8 avviato.\n\n") + e.Message, "Office Manager", MessageBoxButtons.OK, MessageBoxIcon.Error); }
            return 1;
        }
        finally { DeleteFolder(folder); }
    }

    // Il motore gira come amministratore in un processo separato, quindi gli serve un file su disco.
    // La cartella nasce gia' riservata ad amministratori e SYSTEM: nessun altro puo' sostituirne il contenuto.
    private static string ExtractFiles()
    {
        DirectorySecurity security = new DirectorySecurity();
        security.SetAccessRuleProtection(true, false);
        foreach (WellKnownSidType type in new[] { WellKnownSidType.LocalSystemSid, WellKnownSidType.BuiltinAdministratorsSid })
        {
            security.AddAccessRule(new FileSystemAccessRule(new SecurityIdentifier(type, null), FileSystemRights.FullControl,
                InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
        }
        string folder = Path.Combine(DataRoot(), FolderPrefix + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder, security);
        Assembly assembly = Assembly.GetExecutingAssembly();
        foreach (string name in Files)
        {
            using (Stream source = assembly.GetManifestResourceStream(name))
            using (FileStream target = new FileStream(Path.Combine(folder, name), FileMode.CreateNew)) { source.CopyTo(target); }
        }
        return folder;
    }

    private static int RunInterface(string script, bool selftest)
    {
        InitialSessionState state = InitialSessionState.CreateDefault();
        state.ExecutionPolicy = Microsoft.PowerShell.ExecutionPolicy.Bypass;   // vale solo dentro questo programma
        using (Runspace runspace = RunspaceFactory.CreateRunspace(state))
        {
            runspace.ApartmentState = ApartmentState.STA;
            runspace.ThreadOptions = PSThreadOptions.UseCurrentThread;
            runspace.Open();
            using (PowerShell shell = PowerShell.Create())
            {
                shell.Runspace = runspace;
                shell.AddScript("param($file, $test) if ($test) { & $file -Selftest } else { & $file }").AddArgument(script).AddArgument(selftest);
                Collection<PSObject> output = shell.Invoke();
                if (selftest) { foreach (PSObject line in output) { Console.WriteLine(line); } }
                object code = runspace.SessionStateProxy.GetVariable("LASTEXITCODE");
                return code is int ? (int)code : 0;
            }
        }
    }

    private static bool English() { return System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName != "it"; }

    private static string DataRoot() { return Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData); }

    private static void DeleteFolder(string folder)
    {
        if (folder == null) { return; }
        try { Directory.Delete(folder, true); }
        catch (IOException) { }                   // in uso: la elimina RemoveOldFolders a un avvio successivo
        catch (UnauthorizedAccessException) { }
    }

    // Avanzi di un'esecuzione interrotta (es. PC spento a finestra aperta)
    private static void RemoveOldFolders()
    {
        foreach (string folder in Directory.GetDirectories(DataRoot(), FolderPrefix + "*"))
        {
            if (Directory.GetCreationTimeUtc(folder) < DateTime.UtcNow.AddDays(-2)) { DeleteFolder(folder); }
        }
    }
}
