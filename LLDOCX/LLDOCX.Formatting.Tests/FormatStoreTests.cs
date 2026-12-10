using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class FormatStoreTests
{
    string _root, _org, _personal;

    [TestInitialize]
    public void Init()
    {
        _root = Path.Combine(Path.GetTempPath(), "lldocx-formats-" + Guid.NewGuid().ToString("N"));
        _org = Path.Combine(_root, "org");
        _personal = Path.Combine(_root, "personal");
        Directory.CreateDirectory(_org);
    }

    [TestCleanup]
    public void Cleanup()
    {
        if (Directory.Exists(_root)) Directory.Delete(_root, true);
    }

    FormatStore Store() => new FormatStore(_org, _personal);

    void WriteOrg(DocumentFormat f, string fileName = null) =>
        File.WriteAllText(Path.Combine(_org, fileName ?? f.Id + ".json"), FormatSerializer.ToJson(f));

    [TestMethod]
    public void Loads_organization_then_personal_each_sorted_by_name()
    {
        WriteOrg(TestFormats.Empty("Memo"));
        WriteOrg(TestFormats.Empty("letter"));
        var store = Store();
        var mine = store.CreateNew();
        mine.Name = "Alpha";
        store.Save(mine);

        var result = store.LoadAll();
        CollectionAssert.AreEqual(new[] { "letter", "Memo", "Alpha" }, result.Formats.Select(f => f.Name).ToArray());
        CollectionAssert.AreEqual(new[] { FormatSource.Organization, FormatSource.Organization, FormatSource.Personal },
            result.Formats.Select(f => f.Source).ToArray());
        Assert.AreEqual(0, result.Problems.Count);
        Assert.AreEqual(Path.Combine(_personal, mine.Id + ".json"), result.Formats[2].FilePath);
    }

    [TestMethod]
    public void Missing_personal_folder_is_not_a_problem_and_is_created_on_save()
    {
        Assert.AreEqual(0, Store().LoadAll().Problems.Count);
        var f = Store().CreateNew();
        f.Name = "X";
        Store().Save(f);
        Assert.IsTrue(File.Exists(Path.Combine(_personal, f.Id + ".json")));
    }

    [TestMethod]
    public void Missing_organization_folder_is_reported_and_personal_still_loads()
    {
        Directory.Delete(_org);
        var f = Store().CreateNew(); f.Name = "Mine"; Store().Save(f);
        var result = Store().LoadAll();
        Assert.AreEqual(1, result.Formats.Count);
        Assert.AreEqual(1, result.Problems.Count);
        StringAssert.Contains(result.Problems[0].Reason, "organization formats folder");
    }

    [TestMethod]
    public void Bad_files_are_skipped_with_reasons_and_others_still_load()
    {
        WriteOrg(TestFormats.Empty("Good"));
        File.WriteAllText(Path.Combine(_org, "broken.json"), "{ not json");
        File.WriteAllText(Path.Combine(_org, "newer.json"),
            "{\"schemaVersion\":9,\"id\":\"" + Guid.NewGuid() + "\",\"name\":\"Future\"}");
        File.WriteAllText(Path.Combine(_org, "notes.txt"), "ignored");

        var result = Store().LoadAll();
        CollectionAssert.AreEqual(new[] { "Good" }, result.Formats.Select(f => f.Name).ToArray());
        Assert.AreEqual(2, result.Problems.Count);
        Assert.IsTrue(result.Problems.Any(p => p.FilePath.EndsWith("broken.json") && p.Reason.Contains("not a valid format")));
        Assert.IsTrue(result.Problems.Any(p => p.FilePath.EndsWith("newer.json") && p.Reason.Contains("newer version")));
    }

    [TestMethod]
    public void Duplicate_id_keeps_the_organization_format()
    {
        var org = TestFormats.Empty("Org");
        WriteOrg(org);
        Directory.CreateDirectory(_personal);
        var clash = FormatSerializer.Clone(org);
        clash.Name = "Personal clash";
        File.WriteAllText(Path.Combine(_personal, "clash.json"), FormatSerializer.ToJson(clash));

        var result = Store().LoadAll();
        CollectionAssert.AreEqual(new[] { "Org" }, result.Formats.Select(f => f.Name).ToArray());
        Assert.IsTrue(result.Problems.Single().Reason.Contains("same ID"));
    }

    [TestMethod]
    public void Leftover_temporary_file_is_ignored()
    {
        Directory.CreateDirectory(_personal);
        File.WriteAllText(Path.Combine(_personal, Guid.NewGuid() + ".json.tmp"), "{ half written");
        var result = Store().LoadAll();
        Assert.AreEqual(0, result.Formats.Count);
        Assert.AreEqual(0, result.Problems.Count);
    }

    [TestMethod]
    public void Saving_again_replaces_the_file()
    {
        var store = Store();
        var f = store.CreateNew(); f.Name = "First"; store.Save(f);
        f.Name = "Second"; store.Save(f);
        Assert.AreEqual(1, Directory.GetFiles(_personal).Length);
        Assert.AreEqual("Second", store.LoadAll().Formats.Single().Name);
    }

    [TestMethod]
    public void Organization_formats_cannot_be_saved_or_deleted()
    {
        WriteOrg(TestFormats.Empty("Org"));
        var org = Store().LoadAll().Formats.Single();
        Assert.ThrowsException<InvalidOperationException>(() => Store().Save(org));
        Assert.ThrowsException<InvalidOperationException>(() => Store().Delete(org));
        Assert.AreEqual(1, Directory.GetFiles(_org).Length);
    }

    [TestMethod]
    public void Copy_is_personal_independent_and_uniquely_named()
    {
        WriteOrg(TestFormats.Full("Letter"));
        var store = Store();
        var formats = store.LoadAll().Formats;
        var org = formats.Single();

        var copy = store.Copy(org, formats);
        Assert.AreEqual("Copy of Letter", copy.Name);
        Assert.AreEqual(FormatSource.Personal, copy.Source);
        Assert.AreNotEqual(org.Id, copy.Id);
        Assert.IsNull(copy.FilePath);
        copy.GetRole(FormatRole.Body).FontSize = 30;
        Assert.AreEqual(12.0, org.GetRole(FormatRole.Body).FontSize);

        store.Save(copy);
        var again = store.Copy(org, store.LoadAll().Formats);
        Assert.AreEqual("Copy of Letter (2)", again.Name);
    }

    [TestMethod]
    public void Delete_removes_the_file()
    {
        var store = Store();
        var f = store.CreateNew(); f.Name = "Gone"; store.Save(f);
        store.Delete(f);
        Assert.AreEqual(0, store.LoadAll().Formats.Count);
        store.Delete(f); // deleting twice is harmless
    }

    [TestMethod]
    public void Saving_a_hand_named_personal_file_updates_that_file()
    {
        Directory.CreateDirectory(_personal);
        File.WriteAllText(Path.Combine(_personal, "smith-letter.json"), FormatSerializer.ToJson(TestFormats.Empty("Hand")));
        var store = Store();
        var f = store.LoadAll().Formats.Single();
        f.Name = "Hand 2";
        store.Save(f);

        var files = Directory.GetFiles(_personal, "*.json");
        CollectionAssert.AreEqual(new[] { "smith-letter.json" }, files.Select(p => Path.GetFileName(p)).ToArray());
        var result = store.LoadAll();
        Assert.AreEqual(0, result.Problems.Count);
        CollectionAssert.AreEqual(new[] { "Hand 2" }, result.Formats.Select(x => x.Name).ToArray());
    }

    [TestMethod]
    public void Deleting_a_hand_named_personal_file_removes_it()
    {
        Directory.CreateDirectory(_personal);
        string path = Path.Combine(_personal, "smith-letter.json");
        File.WriteAllText(path, FormatSerializer.ToJson(TestFormats.Empty("Hand")));
        var store = Store();
        var f = store.LoadAll().Formats.Single();
        store.Delete(f);

        Assert.IsFalse(File.Exists(path));
        Assert.AreEqual(0, store.LoadAll().Formats.Count);
    }

    [TestMethod]
    public void CreateNew_has_a_new_id_and_no_settings()
    {
        var f = Store().CreateNew();
        Assert.IsTrue(Guid.TryParse(f.Id, out _));
        Assert.AreEqual("", f.Name);
        Assert.AreEqual(FormatSource.Personal, f.Source);
        Assert.AreEqual(0, f.Roles.Count);
        Assert.IsNull(f.Page.Paper);
    }

    [TestMethod]
    public void Saving_a_personal_format_whose_file_is_outside_the_personal_folder_leaves_that_file_alone()
    {
        var outside = TestFormats.Empty("Outside");
        WriteOrg(outside);
        string outsidePath = Path.Combine(_org, outside.Id + ".json");
        byte[] before = File.ReadAllBytes(outsidePath);

        var f = TestFormats.Empty("Edited");
        f.Id = outside.Id;
        f.Source = FormatSource.Personal;
        f.FilePath = outsidePath;
        Store().Save(f);

        string expected = Path.Combine(_personal, f.Id + ".json");
        Assert.IsTrue(File.Exists(expected));
        Assert.AreEqual(expected, f.FilePath);
        CollectionAssert.AreEqual(before, File.ReadAllBytes(outsidePath));
    }
}
