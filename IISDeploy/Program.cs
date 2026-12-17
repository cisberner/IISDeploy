using IISDeploy.Core;
using Microsoft.Web.Administration;

namespace IISDeploymentHelper;

class Program
{
    static void Main(string[] args)
    {
        var service = new DeploymentService(Console.WriteLine);

        Console.WriteLine("Searching for ZIP deployment file...");

        var currentDirectory = Directory.GetCurrentDirectory();
        var zipFiles = DeploymentService.FindZipFiles(currentDirectory).ToList();

        if (zipFiles.Count != 1)
        {
            Console.WriteLine($"ERROR: Expected exactly one ZIP file, but found {zipFiles.Count}.");
            return;
        }

        var zipFile = zipFiles[0];
        Console.WriteLine($"Found ZIP: {Path.GetFileName(zipFile)}");

        Console.WriteLine("\nListing installed IIS sites:");
        Console.WriteLine($"");

        var sites = service.GetSites();

        for (int i = 0; i < sites.Count; i++)
        {
            Console.WriteLine($"{i + 1}: {sites[i].Name}");
        }

        Console.WriteLine($"");
        Console.WriteLine($"{sites.Count + 1}: Create New Site");
        Console.WriteLine($"");
        Console.WriteLine($"{sites.Count + 2}: {"Cancel"}");

        Console.Write("\nEnter the number of the site to deploy to (or create new): ");
        var input = Console.ReadLine();

        if (!int.TryParse(input, out int selectedIndex))
        {
            Console.WriteLine("ERROR: Invalid selection. Please enter a number.");
            return;
        }

        if (selectedIndex == sites.Count + 2)
            return;

        if (selectedIndex == sites.Count + 1)
        {
            CreateNewSite(service, zipFile);
            return;
        }

        if (selectedIndex < 1 || selectedIndex > sites.Count)
        {
            Console.WriteLine("ERROR: Invalid selection.");
            return;
        }

        var selectedSite = sites[selectedIndex - 1];
        if (ReadHostingSettings() is not { } hostingSettings)
            return;

        service.DeployToSite(selectedSite.Name, zipFile, hostingSettings);
    }

    static void CreateNewSite(DeploymentService service, string zipFile)
    {
        Console.Write("Enter the name for the new IIS site: ");
        var siteName = Console.ReadLine()?.Trim();

        if (string.IsNullOrWhiteSpace(siteName))
        {
            Console.WriteLine("ERROR: Site name cannot be empty.");
            return;
        }

        Console.Write("Enter port number to bind the site to (default 443): ");
        var portInput = Console.ReadLine();
        int port = int.TryParse(portInput, out int parsedPort) ? parsedPort : 443;

        if (ReadHostingSettings() is not { } hostingSettings)
            return;

        service.CreateNewSite(zipFile, siteName, port, hostingSettings: hostingSettings);
    }

    // Asks for the application pool's Start Mode, Idle Time-out and recycle interval and the
    // site's Preload Enabled; Enter keeps the default shown, which keeps the application warm
    // and running. Anything else that is no valid answer is an error, never the default: null
    // then, and nothing is deployed.
    static HostingSettings? ReadHostingSettings()
    {
        Console.Write("Application pool start mode - AlwaysRunning or OnDemand (default AlwaysRunning): ");
        StartMode startMode;
        switch (Console.ReadLine()?.Trim().ToUpperInvariant())
        {
            case null or "" or "ALWAYSRUNNING": startMode = StartMode.AlwaysRunning; break;
            case "ONDEMAND": startMode = StartMode.OnDemand; break;
            default:
                Console.WriteLine("ERROR: Invalid start mode. Enter AlwaysRunning or OnDemand.");
                return null;
        }

        if (ReadMinutes("Application pool idle time-out", HostingSettings.MaxIdleTimeoutMinutes) is not int idleTimeout)
            return null;

        if (ReadMinutes("Application pool regular recycle interval", HostingSettings.MaxRecycleIntervalMinutes) is not int recycleInterval)
            return null;

        Console.Write("Site preload enabled - Y or N (default Y): ");
        bool preload;
        switch (Console.ReadLine()?.Trim().ToUpperInvariant())
        {
            case null or "" or "Y" or "YES": preload = true; break;
            case "N" or "NO": preload = false; break;
            default:
                Console.WriteLine("ERROR: Invalid answer for preload enabled. Enter Y or N.");
                return null;
        }

        return new HostingSettings
        {
            StartMode = startMode,
            IdleTimeoutMinutes = idleTimeout,
            RecycleIntervalMinutes = recycleInterval,
            PreloadEnabled = preload,
        };
    }

    // Asks for a number of minutes: Enter is the default of 0, and text that is no number from 0
    // to the maximum is an error (null).
    static int? ReadMinutes(string setting, int maximum)
    {
        Console.Write($"{setting} in minutes, 0 = never (default 0): ");
        var input = Console.ReadLine()?.Trim();
        if (string.IsNullOrEmpty(input))
            return 0;

        if (int.TryParse(input, out int minutes) && minutes >= 0 && minutes <= maximum)
            return minutes;

        Console.WriteLine($"ERROR: Invalid value '{input}'. {setting}: enter a number from 0 to {maximum}.");
        return null;
    }
}
