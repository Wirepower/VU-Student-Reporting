namespace VUSR.SharePoint.Core;

public sealed class SharePointProvisioner : ISharePointProvisioner
{
    private readonly ISiteStore _store;
    private readonly IReadOnlyCollection<string> _skip;

    /// <summary>When false (the default), Set up SharePoint does not add the built-in UEE30820_TEST student to a live site.</summary>
    public bool SeedBuiltInTestStudent { get; init; }

    /// <param name="skip">7.0.0: titles this site does not need (inside Electrotechnology Hub: SharePointSchema.ProvidedByVuTimetable).</param>
    public SharePointProvisioner(ISiteStore store, IReadOnlyCollection<string>? skip = null, bool seedBuiltInTestStudent = false)
    {
        _store = store ?? throw new ArgumentNullException(nameof(store));
        _skip = skip ?? Array.Empty<string>();
        SeedBuiltInTestStudent = seedBuiltInTestStudent;
    }

    async Task<string?> MaybeSeedTestStudentAsync(CancellationToken cancellationToken) =>
        SeedBuiltInTestStudent ? await FrankTestStudent.EnsureInStoreAsync(_store, cancellationToken).ConfigureAwait(false) : null;

    public async Task<ProvisionCheckResult> CheckAsync(CancellationToken cancellationToken = default)
    {
        var required = SharePointSchema.RequiredTitles.Where(t => !_skip.Contains(t, StringComparer.OrdinalIgnoreCase)).ToArray();
        var existing = await _store.GetExistingTitlesAsync(cancellationToken).ConfigureAwait(false);
        var existingSet = new HashSet<string>(existing, StringComparer.OrdinalIgnoreCase);

        var present = required.Where(existingSet.Contains).ToArray();
        var missing = required.Where(t => !existingSet.Contains(t)).ToArray();

        var status = missing.Length == 0
            ? ProvisionStatus.Ready
            : present.Length == 0
                ? ProvisionStatus.NotSetUp
                : ProvisionStatus.Partial;

        return new ProvisionCheckResult
        {
            Status = status,
            Required = required,
            Present = present,
            Missing = missing
        };
    }

    public async Task<ProvisionActionResult> CreateAllAsync(
        IProgress<ProvisionProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        var check = await CheckAsync(cancellationToken).ConfigureAwait(false);
        if (check.Status == ProvisionStatus.Ready)
        {
            return await SeedEmptyDefaultsOrNoChangeAsync(
                "SharePoint is already set up. Nothing was changed.",
                check, progress, cancellationToken).ConfigureAwait(false);
        }

        if (check.Status == ProvisionStatus.Partial)
        {
            return new ProvisionActionResult
            {
                Succeeded = false,
                ChangedAnything = false,
                RefusedBecausePartial = true,
                Message = "Some lists already exist, so a full set-up was not run. " +
                          "Existing lists were not changed. Missing: " +
                          string.Join(", ", check.Missing) +
                          ". You can choose to create the missing lists only.",
                Log = new[]
                {
                    "Check result: partial site.",
                    "Present: " + string.Join(", ", check.Present),
                    "Missing: " + string.Join(", ", check.Missing),
                    "No changes were made."
                }
            };
        }

        return await CreateTitlesAsync(check.Missing, progress, cancellationToken).ConfigureAwait(false);
    }

    public async Task<ProvisionActionResult> CreateMissingOnlyAsync(
        IProgress<ProvisionProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        var check = await CheckAsync(cancellationToken).ConfigureAwait(false);
        if (check.Status == ProvisionStatus.Ready)
        {
            return await SeedEmptyDefaultsOrNoChangeAsync(
                "SharePoint is already set up. Nothing was changed.",
                check, progress, cancellationToken).ConfigureAwait(false);
        }

        if (check.Missing.Count == 0)
        {
            return NoChange("Nothing is missing. Nothing was changed.", check);
        }

        return await CreateTitlesAsync(check.Missing, progress, cancellationToken).ConfigureAwait(false);
    }

    private async Task<ProvisionActionResult> CreateTitlesAsync(
        IReadOnlyList<string> titles,
        IProgress<ProvisionProgress>? progress,
        CancellationToken cancellationToken)
    {
        var log = new List<string>();
        var created = new List<string>();
        var total = titles.Count;
        var current = 0;

        foreach (var title in titles)
        {
            cancellationToken.ThrowIfCancellationRequested();
            current++;
            progress?.Report(new ProvisionProgress($"Creating {title}…", current, total));

            // Never touch a list that already exists (defence in depth).
            if (await _store.ExistsAsync(title, cancellationToken).ConfigureAwait(false))
            {
                log.Add($"{title}: already exists, left unchanged.");
                continue;
            }

            var list = SharePointSchema.FindList(title);
            if (list is not null)
            {
                await _store.CreateListAsync(list, cancellationToken).ConfigureAwait(false);
                if (list.SeedItems is { Count: > 0 })
                {
                    await _store.SeedItemsAsync(list.Title, list.SeedItems, cancellationToken).ConfigureAwait(false);
                    log.Add($"{title}: created with {list.Columns.Count} columns and {list.SeedItems.Count} seed row(s).");
                }
                else
                {
                    log.Add($"{title}: created with {list.Columns.Count} columns.");
                }

                created.Add(title);
                continue;
            }

            var library = SharePointSchema.FindLibrary(title);
            if (library is not null)
            {
                await _store.CreateLibraryAsync(library, cancellationToken).ConfigureAwait(false);
                log.Add($"{title}: document library created.");
                created.Add(title);
                continue;
            }

            log.Add($"{title}: unknown in the schema, skipped.");
        }

        var seeded = await SeedEmptyBuiltinListsAsync(progress, cancellationToken, log).ConfigureAwait(false);
        var testStudent = await MaybeSeedTestStudentAsync(cancellationToken).ConfigureAwait(false);
        if (testStudent is not null) log.Add(testStudent);
        var lea = await EnsureLeaStructureAsync(progress, cancellationToken, log).ConfigureAwait(false);

        progress?.Report(new ProvisionProgress("Finished.", total, total));

        var message = created.Count == 0 && seeded.Count == 0 && testStudent is null && !lea
            ? "No new lists were created."
            : (created.Count == 0 ? "" : "Created: " + string.Join(", ", created) + ".")
              + (seeded.Count == 0 ? "" : (created.Count == 0 ? "" : " ") + "Filled empty defaults: " + string.Join(", ", seeded) + ".")
              + (testStudent is null ? "" : " " + testStudent);

        return new ProvisionActionResult
        {
            Succeeded = true,
            ChangedAnything = created.Count > 0 || seeded.Count > 0 || testStudent is not null || lea,
            Message = message.Trim(),
            Created = created,
            Log = log
        };
    }

    private async Task<ProvisionActionResult> SeedEmptyDefaultsOrNoChangeAsync(
        string alreadyReadyMessage,
        ProvisionCheckResult check,
        IProgress<ProvisionProgress>? progress,
        CancellationToken cancellationToken)
    {
        var log = new List<string> { alreadyReadyMessage, "Present: " + string.Join(", ", check.Present) };
        var seeded = await SeedEmptyBuiltinListsAsync(progress, cancellationToken, log).ConfigureAwait(false);
        var testStudent = await MaybeSeedTestStudentAsync(cancellationToken).ConfigureAwait(false);
        if (testStudent is not null) log.Add(testStudent);
        var lea = await EnsureLeaStructureAsync(progress, cancellationToken, log).ConfigureAwait(false);
        if (seeded.Count == 0 && testStudent is null && !lea)
            return NoChange(alreadyReadyMessage, check);

        var message = "SharePoint was already set up.";
        if (seeded.Count > 0) message += " Filled empty defaults: " + string.Join(", ", seeded) + ".";
        if (testStudent is not null) message += " " + testStudent;
        return new ProvisionActionResult
        {
            Succeeded = true,
            ChangedAnything = true,
            Message = message.Trim(),
            Log = log
        };
    }

    /// <summary>
    /// Fills Email Templates, the unit catalogue, Email Settings and Teacher List
    /// only when that list exists and has no rows. Existing items are never overwritten.
    /// </summary>
    private async Task<IReadOnlyList<string>> SeedEmptyBuiltinListsAsync(
        IProgress<ProvisionProgress>? progress,
        CancellationToken cancellationToken,
        List<string> log)
    {
        var seeded = new List<string>();
        foreach (var title in new[]
                 {
                     SharePointSchema.EmailTemplates,
                     SharePointSchema.Uee30820Units,
                     SharePointSchema.EmailSettings,
                     SharePointSchema.TeacherList,
                     SharePointSchema.Settings,
                     SharePointSchema.Qualifications
                 })
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (_skip.Contains(title, StringComparer.OrdinalIgnoreCase)) continue;
            if (!await _store.ExistsAsync(title, cancellationToken).ConfigureAwait(false))
                continue;

            var existing = await _store.GetItemsAsync(title, cancellationToken).ConfigureAwait(false);
            if (existing.Count > 0)
                continue;

            var list = SharePointSchema.FindList(title);
            if (list?.SeedItems is not { Count: > 0 })
                continue;

            progress?.Report(new ProvisionProgress($"Filling built-in defaults for {title}…", 0, 1));
            await _store.SeedItemsAsync(list.Title, list.SeedItems, cancellationToken).ConfigureAwait(false);
            log.Add($"{title}: filled with {list.SeedItems.Count} built-in default row(s).");
            seeded.Add(title);
        }

        return seeded;
    }

    private async Task<bool> EnsureLeaStructureAsync(
        IProgress<ProvisionProgress>? progress,
        CancellationToken cancellationToken,
        List<string> log)
    {
        var changed = false;
        try
        {
            var folder = LeaFolderNames.DefaultFolder;
            if (await _store.ExistsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false))
            {
                var items = await _store.GetItemsAsync(SharePointSchema.Settings, cancellationToken).ConfigureAwait(false);
                if (items.Count > 0 && items[0].TryGetValue(LeaFolderNames.SettingsField, out var value) &&
                    !string.IsNullOrWhiteSpace(value?.ToString()))
                    folder = LeaFolderNames.Sanitize(value!.ToString());
            }

            progress?.Report(new ProvisionProgress("Checking the LEA Authorisation Forms folder…", 0, 1));
            var existed = await _store.ExistsAsync(SharePointSchema.LeaFormsLibrary, cancellationToken).ConfigureAwait(false);
            await LeaLibrarySetup.EnsureAsync(_store, folder, cancellationToken).ConfigureAwait(false);
            if (!existed)
            {
                log.Add(SharePointSchema.LeaFormsLibrary + ": document library created.");
                changed = true;
            }
            log.Add(SharePointSchema.LeaFormsLibrary + " folder \"" + folder + "\" is ready.");
        }
        catch (Exception ex)
        {
            log.Add("LEA library/folder could not be prepared: " + ex.Message);
        }

        try
        {
            var added = await LeaEmailTemplateStore.EnsureSeededAsync(_store, cancellationToken).ConfigureAwait(false);
            if (added > 0)
            {
                log.Add("Authority email templates: added " + added + " default row(s).");
                changed = true;
            }
        }
        catch (Exception ex)
        {
            log.Add("Authority email templates could not be seeded: " + ex.Message);
        }

        return changed;
    }

    private static ProvisionActionResult NoChange(string message, ProvisionCheckResult check) =>
        new()
        {
            Succeeded = true,
            ChangedAnything = false,
            Message = message,
            Log = new[] { message, "Present: " + string.Join(", ", check.Present) }
        };
}

public sealed class OwnerAccess : IOwnerAccess
{
    private readonly ISiteStore _store;

    public OwnerAccess(ISiteStore store) => _store = store;

    public async Task<OwnerAccessResult> CheckAsync(string? userPrincipalName, CancellationToken cancellationToken = default)
    {
        if (!await _store.ExistsAsync(SharePointSchema.Owners, cancellationToken).ConfigureAwait(false))
        {
            return new OwnerAccessResult
            {
                Allowed = true,
                Reason = "The owners list has not been set up yet, so Owner mode is available for the first set-up."
            };
        }

        var items = await _store.GetItemsAsync(SharePointSchema.Owners, cancellationToken).ConfigureAwait(false);
        if (items.Count == 0)
        {
            return new OwnerAccessResult
            {
                Allowed = true,
                Reason = "The owners list is empty, so Owner mode is available. Add people to SAR_Owners when you are ready to restrict it."
            };
        }

        if (string.IsNullOrWhiteSpace(userPrincipalName))
        {
            return new OwnerAccessResult
            {
                Allowed = false,
                Reason = "Owner mode is limited to people listed in SAR_Owners. Sign in first."
            };
        }

        var match = items.Any(item =>
            HasValue(item, "UserPrincipalName", userPrincipalName) ||
            HasValue(item, "Email", userPrincipalName));

        return match
            ? new OwnerAccessResult { Allowed = true, Reason = "You are listed in SAR_Owners." }
            : new OwnerAccessResult
            {
                Allowed = false,
                Reason = "Your sign-in is not listed in SAR_Owners, so Owner mode is not available."
            };
    }

    private static bool HasValue(IReadOnlyDictionary<string, object?> item, string key, string expected)
    {
        foreach (var pair in item)
        {
            if (!string.Equals(pair.Key, key, StringComparison.OrdinalIgnoreCase)) continue;
            var value = pair.Value?.ToString();
            if (!string.IsNullOrWhiteSpace(value) &&
                string.Equals(value.Trim(), expected.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }
        return false;
    }
}
