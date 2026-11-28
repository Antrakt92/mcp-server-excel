using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;
using Xunit;
using Xunit.Abstractions;

namespace Sbroenne.ExcelMcp.ComInterop.Tests.Unit;

[Trait("Category", "Unit")]
[Trait("Feature", "SessionLifecycle")]
[Trait("Layer", "ComInterop")]
[Trait("RequiresExcel", "false")]
[Trait("Speed", "Fast")]
public sealed class WorkbookPhysicalOwnershipTests(ITestOutputHelper output)
{
    [Fact]
    public void Reservations_RepublishingLocalClaimsDoesNotAllocateMaximumPathBuffers()
    {
        WithDirectory((_, actual, _) =>
        {
            var claims = new WorkbookPathReservations<string>();
            var paths = Enumerable.Range(0, 32).Select(i => Path.Combine(actual, $"book-{i}.xlsx")).ToArray();
            foreach (var path in paths)
            {
                File.WriteAllText(path, "synthetic");
                Assert.True(claims.TryAdd(path, path));
            }

            foreach (var path in paths)
                Assert.True(claims.TryPublish(path, path, static _ => false));

            var start = GC.GetAllocatedBytesForCurrentThread();
            foreach (var path in paths)
                Assert.True(claims.TryPublish(path, path, static _ => false));
            var allocated = GC.GetAllocatedBytesForCurrentThread() - start;

            output.WriteLine($"Re-publishing 32 local paths allocated {allocated:N0} bytes.");
            Assert.True(allocated < 16 * 1024 * 1024,
                $"Re-publishing 32 local paths allocated {allocated:N0} bytes.");
        });
    }

    [Fact]
    public void Reservations_PollSweepsReadEachSteadyClaimOnceApartFromFreshTargets()
    {
        WithDirectory((_, actual, _) =>
        {
            var reads = 0;
            var claims = new WorkbookPathReservations<string>(readIdentity: path =>
            {
                reads++;
                return WorkbookFileIdentity.Read(path);
            });
            var paths = Enumerable.Range(0, 32).Select(i => Path.Combine(actual, $"sweep-{i}.xlsx")).ToArray();
            foreach (var path in paths)
            {
                File.WriteAllText(path, "synthetic");
                Assert.True(claims.TryAdd(path, path));
            }

            reads = 0;
            foreach (var path in paths)
                Assert.True(claims.TryPublish(path, path, static _ => false));
            Assert.Equal(paths.Length * (paths.Length + 1), reads);

            for (var poll = 0; poll < 2; poll++)
            {
                reads = 0;
                var sweep = claims.BeginPublicationSweep();
                foreach (var path in paths)
                    Assert.True(sweep.TryPublish(path, path, static _ => false));
                Assert.Equal(2 * paths.Length, reads);
            }
            Assert.Equal(paths.Order(StringComparer.OrdinalIgnoreCase),
                claims.Select(claim => claim.Value).Order(StringComparer.OrdinalIgnoreCase));
        });
    }

    [Fact]
    public void Reservations_PollSweepRechecksAnIdentityChangeAndFreshAdmission()
    {
        WithDirectory((root, actual, _) =>
        {
            var original = Path.Combine(actual, "original.xlsx");
            var second = Path.Combine(actual, "second.xlsx");
            var hardLink = Path.Combine(root, "hardlink.xlsx");
            File.WriteAllText(original, "original");
            File.WriteAllText(second, "second");
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(original, "original"));
            Assert.True(claims.TryAdd(second, "second"));
            var sweep = claims.BeginPublicationSweep();
            Assert.True(sweep.TryPublish(original, "original", static _ => false));

            File.Delete(second);
            Link(second, original);
            Assert.False(sweep.TryPublish(second, "second", static _ => false));
            Assert.False(sweep.TryPublish(original, "original", static _ => false));
            Assert.Equal("second", claims.Single(claim => claim.Key == second).Value);

            File.Delete(second);
            File.WriteAllText(second, "replacement");
            Link(hardLink, second);
            Assert.False(claims.TryAdd(hardLink, "unrelated"));
            Assert.True(sweep.TryPublish(second, "second", static _ => false));
            Assert.True(sweep.TryPublish(original, "original", static _ => false));
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Reservations_PollSweepRechecksProvisionalAliasBeforeTransferringIt(bool replaced)
    {
        var root = Path.Combine(Path.GetTempPath(), "excelmcp-sweep");
        var first = Path.Join(root, "first.xlsx");
        var second = Path.Join(root, "second.xlsx");
        var provisional = Path.Join(root, "provisional.xlsx");
        var files = new Dictionary<string, string>
        {
            [first] = "first",
            [second] = "second",
            [provisional] = "pending"
        };
        var claims = new WorkbookPathReservations<string>(readIdentity: path => new(path, files[path]));
        Assert.True(claims.TryAdd(first, "first-owner"));
        Assert.True(claims.TryAdd(second, "second-owner"));
        Assert.True(claims.TryAdd(provisional, "pending-owner"));

        files[provisional] = "second";
        var sweep = claims.BeginPublicationSweep();
        Assert.True(sweep.TryPublish(first, "first-owner", static _ => false));

        if (replaced)
            files[provisional] = "replacement";
        Assert.True(sweep.TryPublish(second, "second-owner", owner => owner == "pending-owner"));
        Assert.Equal(replaced ? "pending-owner" : "second-owner", claims.Single(entry => entry.Key == provisional).Value);
    }

    [Fact]
    public void Reservations_PollSweepRechecksAClaimThatWasMissingWhenTheSweepStarted()
    {
        WithDirectory((_, actual, _) =>
        {
            var original = Path.Combine(actual, "original.xlsx");
            var pending = Path.Combine(actual, "pending.xlsx");
            File.WriteAllText(original, "original");
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(original, "original"));
            Assert.True(claims.TryAdd(pending, "pending"));
            var sweep = claims.BeginPublicationSweep();
            Assert.True(sweep.TryPublish(original, "original", static _ => false));

            Link(pending, original);
            Assert.False(sweep.TryPublish(original, "original", static _ => false));
            Assert.Equal("pending", claims.Single(claim => claim.Key == pending).Value);
        });
    }

    [Fact]
    public void Reservations_PollSweepInvalidatesCachedEvidenceAfterAnUnreadableClaim()
    {
        WithDirectory((_, actual, _) =>
        {
            var first = Path.Combine(actual, "sweep-first.xlsx");
            var second = Path.Combine(actual, "sweep-second.xlsx");
            File.WriteAllText(first, "synthetic");
            File.WriteAllText(second, "synthetic");
            var readFailure = new IOException("Synthetic metadata read failure.");
            var secondUnreadable = false;
            var reads = 0;
            var claims = new WorkbookPathReservations<string>(readIdentity: path =>
            {
                reads++;
                if (secondUnreadable && StringComparer.OrdinalIgnoreCase.Equals(path, second))
                    throw readFailure;
                return WorkbookFileIdentity.Read(path);
            });
            Assert.True(claims.TryAdd(first, "first"));
            Assert.True(claims.TryAdd(second, "second"));

            reads = 0;
            var sweep = claims.BeginPublicationSweep();
            Assert.True(sweep.TryPublish(first, "first", static _ => false));
            Assert.Equal(3, reads);

            secondUnreadable = true;
            Assert.Same(readFailure, Assert.Throws<IOException>(() =>
                sweep.TryPublish(second, "second", static _ => false)));
            Assert.Equal(4, reads);
            Assert.Same(readFailure, Assert.Throws<IOException>(() =>
                sweep.TryPublish(first, "first", static _ => false)));
            Assert.Equal(7, reads);
            Assert.Equal("first", claims.Single(claim => claim.Key == first).Value);
            Assert.Equal("second", claims.Single(claim => claim.Key == second).Value);

            secondUnreadable = false;
            Assert.True(sweep.TryPublish(first, "first", static _ => false));
            Assert.True(sweep.TryPublish(second, "second", static _ => false));
            Assert.Equal(11, reads);
        });
    }

    [Fact]
    public void OwnershipAliases_LongPhysicalPathThroughShortJunctionUsesTheSameFileIdentity()
    {
        WithDirectory((root, actual, _) =>
        {
            var deep = Path.Combine(actual, new string('a', 120), new string('b', 120));
            var junction = Path.Combine(root, "deep-junction");
            var linked = Path.Combine(root, "linked.xlsx");
            Directory.CreateDirectory(deep);
            CreateJunction(junction, deep);
            try
            {
                var target = Path.Combine(junction, "source.xlsx");
                File.WriteAllText(target, "synthetic");
                Link(linked, target);

                var identity = WorkbookFileIdentity.Read(target);
                Assert.Equal(Path.Combine(deep, "source.xlsx"), identity.Path, ignoreCase: true);
                Assert.NotNull(identity.FileKey);
                Assert.Equal(identity.FileKey, WorkbookFileIdentity.Read(linked).FileKey);
            }
            finally
            {
                Directory.Delete(junction);
            }
        });
    }

    [Fact]
    public void Reservations_HardLinksCannotAcquireSeparateOwners()
    {
        WithDirectory((root, actual, alias) =>
        {
            var original = Path.Combine(actual, "source.xlsx");
            var linked = Path.Combine(root, "linked.xlsx");
            File.WriteAllText(original, "synthetic");
            Link(linked, original);
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(original, "first"));
            Assert.False(claims.TryAdd(linked, "second"));
            Assert.True(claims.TryGetValue(linked, out var owner));
            Assert.Equal("first", owner);
            Assert.True(WorkbookLocation.MatchesReportedLocation(original, linked));
        });
    }

    [Fact]
    public void Reservations_CreatedDestinationKeepsClaimAcrossHardLinkTransition()
    {
        WithDirectory((root, actual, alias) =>
        {
            var target = Path.Combine(actual, "new.xlsx");
            var linked = Path.Combine(root, "linked.xlsx");
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(target, "pending"));
            File.WriteAllText(target, "synthetic");
            Link(linked, target);
            Assert.False(claims.TryAdd(linked, "other"));
            Assert.True(claims.TryGetValue(Path.Combine(alias, "new.xlsx"), out var owner));
            Assert.Equal("pending", owner);
            Assert.True(claims.TryRemove(new(target, "pending")));
            Assert.True(claims.TryAdd(linked, "other"));
        });
    }

    [Fact]
    public void Reservations_DanglingKnownPathBlocksUncertainAliasesButAllowsMissingDestination()
    {
        WithDirectory((root, actual, _) =>
        {
            var original = Path.Combine(actual, "source.xlsx");
            var linked = Path.Combine(root, "linked.xlsx");
            var unrelated = Path.Combine(root, "other.xlsx");
            File.WriteAllText(original, "owned");
            Link(linked, original);
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(original, "original"));
            File.Delete(original);

            WithDanglingDirectory(root, actual, () =>
            {
                Assert.True(claims.TryAdd(unrelated, "other"));
                Assert.True(claims.TryGetValue(unrelated, out var otherOwner));
                Assert.Equal("other", otherOwner);
                Assert.Throws<IOException>(() => claims.TryAdd(linked, "duplicate"));
                Assert.Throws<IOException>(() => claims.TryAdd(original, "unresolved"));
                Assert.True(claims.TryRemove(new(original, "original")));
                Assert.True(claims.TryAdd(linked, "new-owner"));
            });
        });
    }

    [Fact]
    public void Reservations_DanglingReplacementPathDoesNotAdmitUnconfirmedHardLink()
    {
        WithDirectory((root, actual, _) =>
        {
            var original = Path.Combine(actual, "source.xlsx");
            var replacement = Path.Combine(root, "replacement.xlsx");
            var linked = Path.Combine(root, "linked.xlsx");
            File.WriteAllText(original, "owned");
            File.WriteAllText(replacement, "replacement");
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(original, "original"));
            File.Move(replacement, original, overwrite: true);
            Link(linked, original);
            File.Delete(original);

            WithDanglingDirectory(root, actual, () =>
            {
                Assert.Throws<IOException>(() => claims.TryAdd(linked, "unconfirmed"));
                Assert.True(claims.TryRemove(new(original, "original")));
                Assert.True(claims.TryAdd(linked, "new-owner"));
            });
        });
    }

    [Fact]
    public void Reservations_DanglingProspectivePathBlocksUncertainExistingFileButAllowsMissingAndRemote()
    {
        WithDirectory((root, actual, _) =>
        {
            var pending = Path.Combine(actual, "pending.xlsx");
            var existing = Path.Combine(root, "existing.xlsx");
            var newPath = Path.Combine(root, "new.xlsx");
            const string remote = "https://example.com/new.xlsx";
            File.WriteAllText(existing, "unrelated");
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(pending, "pending"));

            WithDanglingDirectory(root, actual, () =>
            {
                Assert.Throws<IOException>(() => claims.TryAdd(existing, "existing"));
                Assert.True(claims.TryAdd(newPath, "new"));
                Assert.False(claims.TryAdd(newPath, "duplicate"));
                Assert.True(claims.TryAdd(remote, "remote"));
                Assert.False(claims.TryAdd(remote, "duplicate"));
                Assert.True(claims.TryRemove(new(pending, "pending")));
                Assert.True(claims.TryAdd(existing, "existing"));
            });
        });
    }

    [Fact]
    public void Reservations_SaveAsAliasKeepsDestinationAfterAtomicReplacement()
    {
        WithDirectory((root, actual, alias) =>
        {
            var source = Path.Combine(actual, "source.xlsx");
            var destination = Path.Combine(root, "destination.xlsx");
            var temporary = Path.Combine(root, "replacement.xlsx");
            File.WriteAllText(source, "synthetic-original");
            Link(destination, source);
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(source, "session"));
            Assert.True(claims.TryReserveAlias(destination, "session", owner => owner == "session", out var added));
            Assert.True(added);
            Assert.False(claims.TryReserveAlias(destination, "other", owner => owner == "other", out _));
            File.WriteAllText(temporary, "synthetic-replacement");
            File.Move(temporary, destination, overwrite: true);
            Assert.True(claims.TryRemove(source, out _));
            Assert.True(claims.TryAdd(source, "other-source"));
            Assert.False(claims.TryAdd(destination, "other"));
            Assert.True(claims.TryGetValue(destination, out var owner));
            Assert.Equal("session", owner);
            Assert.True(claims.TryRemove(new(destination, "session")));
            Assert.True(claims.TryAdd(destination, "other"));
        });
    }

    [Fact]
    public void Reservations_SnapshotOfOldPathDoesNotConsumePendingSaveAsAlias()
    {
        WithDirectory((root, actual, alias) =>
        {
            var source = Path.Combine(actual, "source.xlsx");
            var destination = Path.Combine(root, "destination.xlsx");
            var reported = Path.Combine(root, "reported.xlsx");
            File.WriteAllText(source, "synthetic-original");
            Link(destination, source);
            Link(reported, source);
            // Distinct claims for the same session, like a recorded path and
            // the temporary Save As reservation that must survive polling.
            var claims = new WorkbookPathReservations<(string Session, string Kind)>((first, second) =>
                first.Session == second.Session);
            Assert.True(claims.TryAdd(source, ("session", "recorded")));
            Assert.True(claims.TryReserveAlias(destination, ("session", "pending"),
                owner => owner == ("session", "recorded"), out var added));
            Assert.True(added);
            Assert.False(claims.TryReserveAlias(destination, ("session", "pending-2"),
                owner => owner == ("session", "recorded"), out _));
            Assert.True(claims.TryPublish(reported, ("session", "recorded"), _ => false));
            Assert.True(claims.TryRemove(new(destination, ("session", "pending"))));
            Assert.False(claims.TryAdd(destination, ("other", "pending")));
            Assert.True(claims.TryRemove(new(source, ("session", "recorded"))));
            Assert.True(claims.TryRemove(new(reported, ("session", "recorded"))));
            Assert.True(claims.TryAdd(destination, ("other", "pending")));
        });
    }

    [Fact]
    public void Reservations_CompareAndRemoveCannotDropTransferredOrForeignOwner()
    {
        WithDirectory((root, actual, alias) =>
        {
            var source = Path.Combine(actual, "source.xlsx");
            var linked = Path.Combine(root, "linked.xlsx");
            File.WriteAllText(source, "synthetic");
            Link(linked, source);
            var claims = new WorkbookPathReservations<string>();
            Assert.True(claims.TryAdd(source, "pending"));
            Assert.True(claims.TryUpdate(source, "session", "pending"));
            Assert.False(claims.TryRemove(new(source, "pending")));
            Assert.False(claims.TryRemove(new(linked, "foreign")));
            Assert.Throws<InvalidOperationException>(() => claims[linked] = "foreign");
            Assert.True(claims.TryGetValue(linked, out var owner));
            Assert.Equal("session", owner);
            Assert.True(claims.TryRemove(new(linked, "session")));
            Assert.Empty(claims);
        });
    }

    [Fact]
    public void Reservations_RemoteQueriesRemainSeparateAndPrivate()
    {
        var first = WorkbookLocation.GetOwnershipKey("https://example.com/a.xlsx?token=one");
        var second = WorkbookLocation.GetOwnershipKey("https://example.com/a.xlsx?token=two");
        var claims = new WorkbookPathReservations<string>();
        Assert.True(claims.TryAdd(first, "one"));
        Assert.True(claims.TryAdd(second, "two"));
        Assert.True(claims.TryGetValue(first, out var owner));
        Assert.Equal("one", owner);
        Assert.DoesNotContain("token=", string.Join(',', claims.Select(entry => entry.Key)));
    }

    [Fact]
    public void OwnershipAliases_UnresolvedJunctionAndFileAncestorFailClosed()
    {
        WithDirectory((root, actual, alias) =>
        {
            var file = Path.Combine(actual, "not-a-directory");
            File.WriteAllText(file, "synthetic");
            Assert.Throws<IOException>(() => WorkbookLocation.GetOwnershipKey(Path.Combine(file, "new.xlsx")));
            File.Delete(file);
            Directory.Delete(actual);
            Assert.Throws<IOException>(() => WorkbookLocation.GetOwnershipKey(Path.Combine(alias, "new.xlsx")));
        });
    }

    [Fact]
    public void OwnershipAliases_JunctionUsesSameKeyBeforeAndAfterFileCreation()
    {
        WithDirectory((root, actual, alias) =>
        {
            var target = Path.Combine(actual, "new.xlsx");
            var viaAlias = Path.Combine(alias, "new.xlsx");
            var reserved = WorkbookLocation.GetOwnershipKey(target);
            Assert.Equal(reserved, WorkbookLocation.GetOwnershipKey(viaAlias));
            File.WriteAllText(target, "synthetic");
            Assert.Equal(reserved, WorkbookLocation.GetOwnershipKey(target));
            Assert.Equal(reserved, WorkbookLocation.GetOwnershipKey(viaAlias));
            Assert.True(WorkbookLocation.MatchesReportedLocation(reserved, viaAlias));
        });
    }

    [Fact]
    public void OwnershipAliases_MissingNestedDestinationUsesPhysicalAncestor()
    {
        WithDirectory((root, actual, alias) =>
        {
            Assert.Equal(WorkbookLocation.GetOwnershipKey(Path.Combine(actual, "missing", "new.xlsx")),
                WorkbookLocation.GetOwnershipKey(Path.Combine(alias, "missing", "new.xlsx")));
        });
    }

    private static void WithDirectory(Action<string, string, string> body)
    {
        var root = Path.Combine(Path.GetTempPath(), "excelmcp-physical-" + Guid.NewGuid().ToString("N"));
        var actual = Path.Combine(root, "actual");
        var alias = Path.Combine(root, "junction");
        Directory.CreateDirectory(actual);
        var primary = Record.Exception(() =>
        {
            CreateJunction(alias, actual);
            body(root, actual, alias);
        });
        var cleanup = Record.Exception(() =>
        {
            // Remove only the reparse entry, then this test's unique temporary root.
            if (new DirectoryInfo(alias).LinkTarget is not null) Directory.Delete(alias);
            Directory.Delete(root, recursive: true);
        });
        if (primary is not null && cleanup is not null) throw new AggregateException(primary, cleanup);
        if (primary is not null || cleanup is not null)
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture((primary ?? cleanup)!).Throw();
    }

    private static void WithDanglingDirectory(string root, string path, Action body)
    {
        Directory.Delete(path);
        try
        {
            CreateJunction(path, Path.Combine(root, "absent-directory"));
            body();
        }
        finally
        {
            // Remove the junction entry itself from this fixture root.
            if (new DirectoryInfo(path).LinkTarget is not null)
                Directory.Delete(path);
        }
    }

    private static void CreateJunction(string alias, string target)
    {
        Directory.CreateDirectory(alias);
        using var handle = CreateFile(alias, 0x40000000, 7, IntPtr.Zero, 3, 0x02200000, IntPtr.Zero);
        if (handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error());
        var substitute = Encoding.Unicode.GetBytes(@"\??\" + target);
        var print = Encoding.Unicode.GetBytes(target);
        var data = new byte[16 + substitute.Length + 2 + print.Length + 2];
        BitConverter.GetBytes(0xA0000003u).CopyTo(data, 0);
        BitConverter.GetBytes((ushort)(data.Length - 8)).CopyTo(data, 4);
        BitConverter.GetBytes((ushort)substitute.Length).CopyTo(data, 10);
        BitConverter.GetBytes((ushort)(substitute.Length + 2)).CopyTo(data, 12);
        BitConverter.GetBytes((ushort)print.Length).CopyTo(data, 14);
        substitute.CopyTo(data, 16);
        print.CopyTo(data, 18 + substitute.Length);
        if (!DeviceIoControl(handle, 0x000900A4, data, data.Length, IntPtr.Zero, 0, out _, IntPtr.Zero))
            throw new Win32Exception(Marshal.GetLastWin32Error());
    }

    private static void Link(string alias, string original)
    {
        if (!CreateHardLink(alias, original, IntPtr.Zero)) throw new Win32Exception(Marshal.GetLastWin32Error());
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CreateHardLink(string alias, string original, IntPtr security);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFile(string path, uint access, uint share, IntPtr security, uint mode, uint flags, IntPtr template);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DeviceIoControl(SafeFileHandle handle, uint code, byte[] input, int inputLength, IntPtr output, int outputLength, out int returned, IntPtr overlapped);
}
