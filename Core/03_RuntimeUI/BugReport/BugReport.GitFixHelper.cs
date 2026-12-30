namespace SKSB_App.Core.RuntimeUI.BugReport;

using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;

/// <summary>
/// Thin, validated wrapper around the <c>git</c> CLI for reviewing / merging / rejecting
/// server-drafted <c>fix/bug-*</c> branches. Arguments are always passed via <c>ArgumentList</c>.
/// </summary>
internal static class BugReportGitFixHelper
{
    private static readonly Regex BranchPattern = new(@"^fix/bug-\d+-[a-z0-9-]+$", RegexOptions.Compiled);
    private static readonly TimeSpan GitTimeout = TimeSpan.FromSeconds(60);

    public static bool IsValidBranch(string? branch) => !string.IsNullOrEmpty(branch) && BranchPattern.IsMatch(branch);

    /// <summary>
    /// Walks up from the app / working directory looking for a <c>.git</c> entry. Falls back to
    /// <c>SKSB_REPO_ROOT</c> and <c>~/Documents/Codes/SKSB_App</c> (when running from %LOCALAPPDATA%\AddIns);
    /// a fallback is accepted only if it has <c>.git</c> and <c>SKSB_App.slnx</c>. Null if none.
    /// </summary>
    public static string? FindRepoRoot()
    {
        foreach (string start in new[] { AppContext.BaseDirectory, Environment.CurrentDirectory })
        {
            try
            {
                var dir = new DirectoryInfo(start);
                while (dir != null)
                {
                    string git = Path.Combine(dir.FullName, ".git");
                    if (Directory.Exists(git) || File.Exists(git)) return dir.FullName;
                    dir = dir.Parent;
                }
            }
            catch { }
        }

        string? userProfile = null;
        try { userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile); } catch { }

        string?[] fallbacks =
        {
            Environment.GetEnvironmentVariable("SKSB_REPO_ROOT"),
            string.IsNullOrWhiteSpace(userProfile) ? null : Path.Combine(userProfile, "Documents", "Codes", "SKSB_App")
        };
        foreach (string? candidate in fallbacks)
        {
            if (string.IsNullOrWhiteSpace(candidate)) continue;
            try
            {
                string root = Path.GetFullPath(candidate.Trim());
                if (!Directory.Exists(root)) continue;
                bool hasGit = Directory.Exists(Path.Combine(root, ".git")) || File.Exists(Path.Combine(root, ".git"));
                if (hasGit && File.Exists(Path.Combine(root, "SKSB_App.slnx"))) return root;
            }
            catch { }
        }
        return null;
    }

    private static async Task<(int ExitCode, string Stdout, string Stderr)> RunGitAsync(string repoRoot, params string[] args)
    {
        var psi = new ProcessStartInfo("git")
        {
            WorkingDirectory = repoRoot,
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8
        };
        foreach (string a in args) psi.ArgumentList.Add(a);

        try
        {
            using var proc = new Process { StartInfo = psi };
            proc.Start();
            var outTask = proc.StandardOutput.ReadToEndAsync();
            var errTask = proc.StandardError.ReadToEndAsync();
            using var cts = new CancellationTokenSource(GitTimeout);
            try
            {
                await proc.WaitForExitAsync(cts.Token).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                try { proc.Kill(entireProcessTree: true); } catch { }
                return (-1, string.Empty, $"git {string.Join(' ', args)} timed out after {GitTimeout.TotalSeconds:0}s.");
            }
            return (proc.ExitCode, await outTask.ConfigureAwait(false), await errTask.ConfigureAwait(false));
        }
        catch (Exception ex)
        {
            return (-1, string.Empty, $"Could not run git: {ex.Message}");
        }
    }

    private static string Describe((int ExitCode, string Stdout, string Stderr) r, string step)
    {
        string err = string.IsNullOrWhiteSpace(r.Stderr) ? r.Stdout : r.Stderr;
        return $"{step} failed (exit {r.ExitCode}):\n{err.Trim()}";
    }

    public static async Task<(bool Ok, string Output)> FetchAndGetDiffAsync(string repoRoot, string branch)
    {
        if (!IsValidBranch(branch)) return (false, $"Refusing invalid branch name '{branch}'.");

        var fetch = await RunGitAsync(repoRoot, "fetch", "origin", "--prune");
        if (fetch.ExitCode != 0) return (false, Describe(fetch, "git fetch"));

        string range = $"origin/main...origin/{branch}";
        var stat = await RunGitAsync(repoRoot, "diff", "--stat", range);
        if (stat.ExitCode != 0) return (false, Describe(stat, "git diff --stat"));
        var diff = await RunGitAsync(repoRoot, "diff", range);
        if (diff.ExitCode != 0) return (false, Describe(diff, "git diff"));

        return (true, stat.Stdout + Environment.NewLine + diff.Stdout);
    }

    public static async Task<(bool Ok, string Message, string? MergeCommit)> MergeFixBranchAsync(string repoRoot, string branch)
    {
        if (!IsValidBranch(branch)) return (false, $"Refusing invalid branch name '{branch}'.", null);

        var cur = await RunGitAsync(repoRoot, "branch", "--show-current");
        if (cur.ExitCode != 0) return (false, Describe(cur, "git branch --show-current"), null);
        string current = cur.Stdout.Trim();
        if (current != "main")
            return (false, $"The repository must be on 'main' to merge (currently on '{(current.Length == 0 ? "detached HEAD" : current)}'). Switch to main and try again.", null);

        var status = await RunGitAsync(repoRoot, "status", "--porcelain");
        if (status.ExitCode != 0) return (false, Describe(status, "git status"), null);
        if (!string.IsNullOrWhiteSpace(status.Stdout))
            return (false, "The working tree has uncommitted changes. Commit or stash them first, then retry the merge.", null);

        var fetch = await RunGitAsync(repoRoot, "fetch", "origin", "--prune");
        if (fetch.ExitCode != 0) return (false, Describe(fetch, "git fetch"), null);

        var merge = await RunGitAsync(repoRoot, "merge", "--no-ff", $"origin/{branch}", "-m", $"Merge auto-fix branch {branch}");
        if (merge.ExitCode != 0)
        {
            await RunGitAsync(repoRoot, "merge", "--abort");
            return (false, Describe(merge, "git merge") + "\n\nThe merge was aborted; main is unchanged.", null);
        }

        var rev = await RunGitAsync(repoRoot, "rev-parse", "--short", "HEAD");
        if (rev.ExitCode != 0) return (false, Describe(rev, "git rev-parse") + "\n\nThe merge exists locally but was NOT pushed.", null);
        string sha = rev.Stdout.Trim();

        var pushMain = await RunGitAsync(repoRoot, "push", "origin", "main");
        if (pushMain.ExitCode != 0)
            return (false, Describe(pushMain, "git push origin main") + $"\n\nThe merge commit {sha} exists locally but was NOT pushed.", null);

        var delete = await RunGitAsync(repoRoot, "push", "origin", "--delete", branch);
        if (delete.ExitCode != 0)
            return (false, Describe(delete, $"git push origin --delete {branch}") + $"\n\nMain was merged and pushed ({sha}), but the remote branch was not deleted.", sha);

        return (true, $"Merged {branch} into main ({sha}), pushed main and deleted the remote branch.", sha);
    }

    private static readonly TimeSpan EvaluateTimeout = TimeSpan.FromMinutes(5);

    /// <summary>Runs the server-side auto-debugger for a single bug over ssh (args via ArgumentList, no shell interpolation).</summary>
    public static async Task<(bool Ok, string Message)> EvaluateBugAsync(long bugId, bool force = false, string? userNotes = null)
    {
        if (bugId <= 0) return (false, "Invalid bug id.");

        string trimmedNotes = userNotes?.Trim() ?? string.Empty;
        bool hasNotes = !string.IsNullOrWhiteSpace(trimmedNotes);
        if (hasNotes && trimmedNotes.Length > 4000) trimmedNotes = trimmedNotes[..4000];

        var psi = new ProcessStartInfo("ssh")
        {
            UseShellExecute = false,
            RedirectStandardInput = hasNotes,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8
        };
        psi.ArgumentList.Add("-o");
        psi.ArgumentList.Add("BatchMode=yes");
        psi.ArgumentList.Add("-o");
        psi.ArgumentList.Add("ConnectTimeout=10");
        psi.ArgumentList.Add("sksb-server");
        psi.ArgumentList.Add($"python3 /opt/sksb-bug-watcher/watcher.py --bug-id {bugId}{(force ? " --force" : "")}{(hasNotes ? " --notes-stdin" : "")}");

        try
        {
            using var proc = new Process { StartInfo = psi };
            try
            {
                proc.Start();
            }
            catch (Exception ex)
            {
                return (false, $"Could not launch ssh (is the OpenSSH client installed?): {ex.Message}");
            }

            var outTask = proc.StandardOutput.ReadToEndAsync();
            var errTask = proc.StandardError.ReadToEndAsync();
            if (hasNotes)
            {
                try
                {
                    byte[] bytes = new UTF8Encoding(false).GetBytes(trimmedNotes);
                    var stdin = proc.StandardInput.BaseStream;
                    await stdin.WriteAsync(bytes).ConfigureAwait(false);
                    await stdin.FlushAsync().ConfigureAwait(false);
                }
                catch (IOException) { /* ssh exited early; its output/exit code is reported below */ }
                finally
                {
                    try { proc.StandardInput.Close(); } catch (IOException) { }
                }
            }
            using var cts = new CancellationTokenSource(EvaluateTimeout);
            try
            {
                await proc.WaitForExitAsync(cts.Token).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                try { proc.Kill(entireProcessTree: true); } catch { }
                return (false, $"Evaluation timed out after {EvaluateTimeout.TotalMinutes:0} minutes.");
            }

            string stdout = (await outTask.ConfigureAwait(false)).Trim();
            string stderr = (await errTask.ConfigureAwait(false)).Trim();
            string combined = string.IsNullOrEmpty(stderr) ? stdout : (string.IsNullOrEmpty(stdout) ? stderr : stdout + "\n" + stderr);
            const int max = 1500;
            if (combined.Length > max) combined = "..." + combined[^max..];
            if (combined.Length == 0) combined = proc.ExitCode == 0 ? "Evaluation finished." : $"ssh exited with code {proc.ExitCode}.";
            return (proc.ExitCode == 0, combined);
        }
        catch (Exception ex)
        {
            return (false, $"Evaluation failed: {ex.Message}");
        }
    }

    public static async Task<(bool Ok, string Message)> RejectFixBranchAsync(string repoRoot, string branch)
    {
        if (!IsValidBranch(branch)) return (false, $"Refusing invalid branch name '{branch}'.");

        var fetch = await RunGitAsync(repoRoot, "fetch", "origin", "--prune");
        if (fetch.ExitCode != 0) return (false, Describe(fetch, "git fetch"));

        var delete = await RunGitAsync(repoRoot, "push", "origin", "--delete", branch);
        if (delete.ExitCode != 0) return (false, Describe(delete, $"git push origin --delete {branch}"));

        return (true, $"Deleted remote branch {branch}.");
    }
}
