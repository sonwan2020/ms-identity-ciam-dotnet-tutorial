using Azure.Identity;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using MsIdWebApp.Models;
using System.Diagnostics;

namespace MsIdWebApp.Controllers;

[Authorize]
public class HomeController : Controller
{
    //private readonly GraphServiceClient _graphServiceClient;

    private readonly ILogger<HomeController> _logger;

    public HomeController(ILogger<HomeController> logger)
    {
        _logger = logger;
    }

    //public HomeController(GraphServiceClient graphServiceClient, ILogger<HomeController> logger)
    //{
    //    _graphServiceClient = graphServiceClient;
    //    _logger = logger;
    //}

    // [AuthorizeForScopes(Scopes = new string[] { "user.read" })]
    public IActionResult Index()
    {
        // var user = await _graphServiceClient.Me.GetAsync();
        // var user = await _graphServiceClient.Users["wangstoney@126.com"].GetAsync();
        // _logger.LogInformation("User {UserDisplayName} has signed in.", user?.DisplayName);

        //var groups = await _graphServiceClient.Me.MemberOf.GraphGroup.GetAsync();

        //var groupNames = groups?.Value?.ToArray().Select(g => g.DisplayName).ToList() ?? [];

        //_logger.LogInformation("User is a member of the following groups: {GroupNames}", string.Join(", ", groupNames));

        return View();
    }

    public async Task<string> UserName()
    {
        var graphClient = GetGraphClient(
            "1c314cd5-e96b-40c2-b657-b602c1a10bf0",
            "41f21792-2c05-447e-b9ae-f349f00774cd",
            "");
        try
        {
            var users = await graphClient.Users.GetAsync();
            if (users == null || users.Value == null || users.Value.Count == 0)
            {
                return "No users found.";
            }
            return string.Join(", ", users.Value.Select(u => u.DisplayName));
        }
        catch (Exception ex)
        {
            return "Error: " + ex.Message;
        }

    }

    public IActionResult Privacy()
    {
        return View();
    }

    [AllowAnonymous]
    [ResponseCache(Duration = 0, Location = ResponseCacheLocation.None, NoStore = true)]
    public IActionResult Error()
    {
        return View(new ErrorViewModel { RequestId = Activity.Current?.Id ?? HttpContext.TraceIdentifier });
    }

    private GraphServiceClient GetGraphClient(string tenantId, string clientId, string clientSecret)
    {
        var credential = new ClientSecretCredential(tenantId, clientId, clientSecret);
        return new GraphServiceClient(credential, new[] { "https://graph.microsoft.com/.default" });
    }
}
