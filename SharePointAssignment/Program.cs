using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using PnP.Core.Services;
using PnP.Core.Model.SharePoint;
using PnP.Core.Auth.Services.Builder.Configuration;
using PnP.Core.Services.Builder.Configuration;

internal class Program
{
    private const string SiteKey = "TargetSite";

    static async Task Main(string[] args)
    {
        using IHost host = Host.CreateDefaultBuilder(args)
            .ConfigureAppConfiguration(cfg =>
            {
                cfg.AddJsonFile("appsettings.json", optional: false, reloadOnChange: false);
            })
            .ConfigureServices((context, services) =>
            {
                services.AddPnPCore();
                services.Configure<PnPCoreOptions>(context.Configuration.GetSection("PnPCore"));

                services.AddPnPCoreAuthentication();
                services.Configure<PnPCoreAuthenticationOptions>(context.Configuration.GetSection("PnPCoreAuthentication"));
            })
            .Build();

        var factory = host.Services.GetRequiredService<IPnPContextFactory>();

        using var pnpContext = await factory.CreateAsync(SiteKey);

        var listTitle = $"ToDoList_{DateTime.UtcNow:yyyyMMdd_HHmmss}";

        var list = await pnpContext.Web.Lists.AddAsync(listTitle, ListTemplateType.GenericList);
        for (int i = 1; i <= 5; i++)
        {
            var values = new Dictionary<string, object>
            {
                { "Title", $"Task {i}" }
            };

            await list.Items.AddBatchAsync(values);
        }

        await pnpContext.ExecuteAsync();
    }
}
