using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

internal sealed class OfflineAuthService : IAuthService
{
    public bool IsSignedIn => true;
    public string? DisplayName => "Offline test user";
    public string? UserPrincipalName => "offline-test@local";
    public string StatusLine => "Signed in as Offline test user (no Microsoft sign-in).";

    public Task<bool> SignInAsync(CancellationToken cancellationToken = default) => Task.FromResult(true);

    public Task SignOutAsync() => Task.CompletedTask;

    public Task<string?> GetAccessTokenAsync(CancellationToken cancellationToken = default) =>
        Task.FromResult<string?>(null);
}
