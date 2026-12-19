using System.Net;
using System.Text.Json;

namespace VUSR.SharePoint.Core;

/// <summary>One candidate collected from an Exemplar /users response, matching V3.2.</summary>
public sealed class ExemplarUserCandidate
{
    public string Id { get; init; } = "";
    public string FirstName { get; init; } = "";
    public string LastName { get; init; } = "";
    public string Email { get; init; } = "";
}

/// <summary>
/// Student search URL, JSON candidate collection and best-candidate selection,
/// kept in line with V3.2's FindStudentAsync / CollectUserCandidates / SelectBestCandidate.
/// </summary>
public static class ExemplarUserSearch
{
    public static string BuildSearchPath(string? firstName, string? lastName, string? email)
    {
        if (!string.IsNullOrWhiteSpace(email))
            return "/api/v1/users?roles=STUDENT&email=" + WebUtility.UrlEncode(email.Trim());
        return "/api/v1/users?roles=STUDENT&firstName=" + WebUtility.UrlEncode(firstName ?? "") +
               "&lastName=" + WebUtility.UrlEncode(lastName ?? "");
    }

    public static string LookupKind(string? email) =>
        string.IsNullOrWhiteSpace(email) ? "name" : "email";

    public static List<ExemplarUserCandidate> Collect(JsonElement element)
    {
        var output = new List<ExemplarUserCandidate>();
        Collect(element, output, 0);
        return output;
    }

    public static void Collect(JsonElement element, List<ExemplarUserCandidate> output, int depth)
    {
        if (depth > 12) return;
        switch (element.ValueKind)
        {
            case JsonValueKind.Object:
                var id = GetString(element, "id", "user_id", "userId");
                var firstName = GetString(element, "first_name", "firstName", "given_name", "givenName");
                var lastName = GetString(element, "last_name", "lastName", "family_name", "familyName");
                var email = GetString(element, "email", "student_email", "personal_email", "emailAddress", "email_address", "user_email", "contact_email");
                if (!string.IsNullOrWhiteSpace(id) &&
                    (!string.IsNullOrWhiteSpace(firstName) || !string.IsNullOrWhiteSpace(lastName) || !string.IsNullOrWhiteSpace(email)))
                {
                    output.Add(new ExemplarUserCandidate
                    {
                        Id = id,
                        FirstName = firstName,
                        LastName = lastName,
                        Email = email
                    });
                }
                foreach (var prop in element.EnumerateObject())
                    Collect(prop.Value, output, depth + 1);
                break;
            case JsonValueKind.Array:
                foreach (var item in element.EnumerateArray())
                    Collect(item, output, depth + 1);
                break;
        }
    }

    public static ExemplarUserCandidate? SelectBest(IReadOnlyList<ExemplarUserCandidate> candidates, string? firstName, string? lastName, string? email)
    {
        if (candidates is null || candidates.Count == 0) return null;

        var normalizedEmail = Normalize(email);
        var normalizedFirst = Normalize(firstName);
        var normalizedLast = Normalize(lastName);

        if (!string.IsNullOrWhiteSpace(normalizedEmail))
        {
            foreach (var candidate in candidates)
            {
                if (Normalize(candidate.Email) == normalizedEmail)
                    return candidate;
            }

            // Email was explicitly provided, so prefer the API-filtered candidate even if
            // the body has no email field. If more than one comes back, only accept a
            // single candidate (or one whose body email already matched above).
            if (candidates.Count == 1)
                return candidates[0];
            return null;
        }

        if (!string.IsNullOrWhiteSpace(normalizedFirst) && !string.IsNullOrWhiteSpace(normalizedLast))
        {
            foreach (var candidate in candidates)
            {
                if (Normalize(candidate.FirstName) == normalizedFirst &&
                    Normalize(candidate.LastName) == normalizedLast)
                    return candidate;
            }
        }

        return candidates[0];
    }

    public static string Normalize(string? value) => (value ?? "").Trim().ToLowerInvariant();

    public static string GetString(JsonElement element, params string[] keys)
    {
        if (element.ValueKind != JsonValueKind.Object) return "";
        foreach (var key in keys)
        {
            if (element.TryGetProperty(key, out var value) && value.ValueKind is JsonValueKind.String or JsonValueKind.Number)
            {
                var text = value.ToString();
                if (!string.IsNullOrWhiteSpace(text)) return text;
            }
        }
        return "";
    }

    /// <summary>Reads a dotted/indexed path such as card_submission.missing_weeks or card_status_counts[0].count.</summary>
    public static int? GetIntegerByPath(JsonElement root, string path)
    {
        var current = root;
        foreach (var raw in path.Split('.'))
        {
            var name = raw;
            int? index = null;
            var bracket = raw.IndexOf('[');
            if (bracket >= 0 && raw.EndsWith("]", StringComparison.Ordinal))
            {
                name = raw[..bracket];
                if (int.TryParse(raw[(bracket + 1)..^1], out var n))
                    index = n;
            }

            if (current.ValueKind != JsonValueKind.Object || !current.TryGetProperty(name, out current))
                return null;
            if (index is int i)
            {
                if (current.ValueKind != JsonValueKind.Array || i < 0 || i >= current.GetArrayLength())
                    return null;
                current = current[i];
            }
        }

        if (current.ValueKind == JsonValueKind.Number && current.TryGetInt32(out var value))
            return value;
        if (current.ValueKind == JsonValueKind.Number && current.TryGetDouble(out var d))
            return (int)Math.Round(d);
        if (current.ValueKind == JsonValueKind.String && int.TryParse(current.GetString(), out var parsed))
            return parsed;
        return null;
    }
}
