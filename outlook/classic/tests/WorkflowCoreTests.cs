using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using EInvoiceViewer.OutlookClassic;

internal static class WorkflowCoreTests {
    private static void Assert(bool condition, string message) {
        if (!condition) {
            throw new Exception("WorkflowCoreTests failed: " + message);
        }
    }

    private static void AssertThrows<TException>(Action action, string message) where TException : Exception {
        try {
            action();
        } catch (TException) {
            return;
        }
        throw new Exception("WorkflowCoreTests expected " + typeof(TException).Name + ": " + message);
    }

    private static void TestConfigRoundtripAndSafety() {
        string tempDir = Path.Combine(Path.GetTempPath(), "belegvisier-wf-cfg-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        try {
            string settingsPath = Path.Combine(tempDir, "workflow-settings.json");
            string exportPath = Path.Combine(tempDir, "export-settings.json");

            // Missing file returns safe defaults with AutomaticMonitoring = false.
            WorkflowSettings defaults = WorkflowConfigStore.Load(settingsPath);
            Assert(defaults.SchemaVersion == WorkflowSettings.CurrentSchemaVersion, "default SchemaVersion");
            Assert(defaults.ExpertMode == false, "default ExpertMode false");
            Assert(defaults.Mailboxes.Count == 0, "default empty mailboxes");

            var profile = new MailboxProfile();
            Assert(profile.AutomaticMonitoring == false, "MailboxProfile.AutomaticMonitoring MUST default to false");
            profile.Id = "mb-1";
            profile.Name = "Buchhaltung";
            profile.StoreId = "store-abc";
            profile.AccountSmtp = "buchhaltung@beispiel.invalid";
            profile.AllMailboxes = false;
            profile.RecipientAddressFilter = "rechnungen@beispiel.invalid";
            profile.ValidActions.SaveInvoice.Enabled = true;
            profile.ValidActions.SaveInvoice.FolderPath = @"C:\Ablage\Eingang";
            profile.ValidActions.SaveInvoice.SubFolderPattern = "{Jahr}/{Monat}";
            profile.ValidActions.SaveInvoice.FileNamePattern = "{Rechnungsdatum}_{Lieferant}_{Rechnungsnummer}";
            profile.ValidActions.SaveInvoice.SaveValidationReportPdf = true;
            profile.ValidActions.SaveInvoice.SaveDataVisualizationPdf = true;
            profile.ValidActions.SaveInvoice.SaveEmbeddedZugferdXml = true;
            profile.ValidActions.SaveMail.Enabled = true;
            profile.ValidActions.SaveMail.FolderPath = @"C:\Ablage\Mails";
            profile.ValidActions.SaveMail.SaveAsMsg = true;
            profile.ValidActions.SaveMail.SaveAsPdf = true;
            profile.ValidActions.SaveMail.EmbedAttachmentsInPdf = true;
            profile.ValidActions.AssignCategory = true;
            profile.ValidActions.CategoryName = "E-Rechnung gültig";
            profile.ValidActions.MoveToOutlookFolder = true;
            profile.ValidActions.MoveTargetFolderPath = @"Posteingang\Verarbeitet";
            profile.ValidActions.MoveTargetEntryId = "entry-1";
            profile.ValidActions.MoveTargetStoreId = "store-abc";
            profile.ValidActions.WriteResultToMail = true;
            profile.ValidActions.WriteResultWithDetails = true;
            profile.ValidActions.ForwardMail = true;
            profile.ValidActions.ForwardToDatev = true;
            profile.ValidActions.ForwardAddress = "datev@beispiel.invalid";
            profile.ValidActions.SendNotification = true;
            profile.ValidActions.NotificationAddress = "info@beispiel.invalid";
            profile.ValidActions.NotificationWithReports = true;

            var settings = new WorkflowSettings();
            settings.DatevAddress = "belege@datev.invalid";
            settings.ExpertMode = true;
            settings.Criteria.TreatWarningsAsErrors = true;
            settings.Criteria.TreatBasicProfilesAsErrors = true;
            settings.Criteria.TreatUnsupportedAsErrors = true;
            settings.Criteria.IgnoredRuleIds.Add(" BR-DE-15 ");
            settings.Criteria.IgnoredRuleIds.Add("br-de-15");
            settings.Criteria.IgnoredRuleIds.Add("");
            settings.DefaultStorage.Enabled = true;
            settings.DefaultStorage.FolderPath = @"C:\Standard";
            settings.Mailboxes.Add(profile);

            WorkflowConfigStore.Save(settings, settingsPath);
            WorkflowSettings reloaded = WorkflowConfigStore.Load(settingsPath);
            Assert(reloaded.SchemaVersion == 1, "reloaded SchemaVersion");
            Assert(reloaded.DatevAddress == "belege@datev.invalid", "reloaded DatevAddress");
            Assert(reloaded.ExpertMode == true, "reloaded ExpertMode");
            Assert(reloaded.Criteria.TreatWarningsAsErrors, "reloaded TreatWarningsAsErrors");
            Assert(reloaded.Criteria.TreatBasicProfilesAsErrors, "reloaded TreatBasicProfilesAsErrors");
            Assert(reloaded.Criteria.TreatUnsupportedAsErrors, "reloaded TreatUnsupportedAsErrors");
            Assert(reloaded.Criteria.IgnoredRuleIds.Count == 1 && reloaded.Criteria.IgnoredRuleIds[0] == "BR-DE-15", "deduped IgnoredRuleIds");
            Assert(reloaded.Mailboxes.Count == 1, "reloaded mailbox count");
            Assert(reloaded.Mailboxes[0].AutomaticMonitoring == false, "reloaded AutomaticMonitoring false");
            Assert(reloaded.Mailboxes[0].ValidActions.SaveInvoice.SaveEmbeddedZugferdXml, "reloaded SaveEmbeddedZugferdXml");
            Assert(reloaded.Mailboxes[0].ValidActions.SaveMail.EmbedAttachmentsInPdf, "reloaded EmbedAttachmentsInPdf");
            Assert(reloaded.Mailboxes[0].ValidActions.ForwardToDatev, "reloaded ForwardToDatev");
            Assert(reloaded.Mailboxes[0].ValidActions.NotificationWithReports, "reloaded NotificationWithReports");

            // Export / Import roundtrip
            WorkflowConfigStore.ExportToFile(reloaded, exportPath);
            WorkflowSettings imported = WorkflowConfigStore.ImportFromFile(exportPath);
            Assert(imported.Mailboxes.Count == 1 && imported.Mailboxes[0].Name == "Buchhaltung", "import/export roundtrip");

            // Legacy migration mapping
            var migrated = new WorkflowSettings();
            Assert(WorkflowConfigStore.ApplyLegacyMigration(migrated, @"C:\Legacy\Ablage", 1), "legacy migration changed");
            Assert(migrated.DefaultStorage.FolderPath == @"C:\Legacy\Ablage", "legacy folder migrated");
            Assert(migrated.DefaultStorage.FileNamePattern == "{Lieferant}_{Rechnungsnummer}", "legacy pattern 1");
            Assert(WorkflowConfigStore.MapLegacyPattern(2) == "{Dateiname}", "legacy pattern 2");
            Assert(WorkflowConfigStore.MapLegacyPattern(0) == StorageTemplate.DefaultFileNamePattern, "legacy pattern 0");

            // Reject missing import file
            AssertThrows<FileNotFoundException>(delegate {
                WorkflowConfigStore.ImportFromFile(Path.Combine(tempDir, "missing.json"));
            }, "missing import file");

            // Reject > 1 MiB file
            string hugePath = Path.Combine(tempDir, "huge.json");
            File.WriteAllBytes(hugePath, new byte[WorkflowConfigStore.MaxSettingsBytes + 1]);
            AssertThrows<InvalidDataException>(delegate {
                WorkflowConfigStore.Load(hugePath);
            }, "oversized settings file");

            // Reject unsupported future schema version
            string futurePath = Path.Combine(tempDir, "future.json");
            File.WriteAllText(futurePath, "{\"SchemaVersion\":99}", Encoding.UTF8);
            AssertThrows<InvalidDataException>(delegate {
                WorkflowConfigStore.ImportFromFile(futurePath);
            }, "future schema version");

            // Reject corrupted JSON
            string corruptPath = Path.Combine(tempDir, "corrupt.json");
            File.WriteAllText(corruptPath, "{not-valid-json", Encoding.UTF8);
            AssertThrows<InvalidDataException>(delegate {
                WorkflowConfigStore.Load(corruptPath);
            }, "corrupt JSON");
        } finally {
            Directory.Delete(tempDir, true);
        }
        Console.WriteLine("WorkflowConfigStore checks passed (roundtrip, defaults, import/export, legacy mapping, limits, corrupt/future schema).");
    }

    private static void TestCriteriaEvaluator() {
        // Null report => NoInvoice
        WorkflowDecision noInvoice = ValidationDecisionEvaluator.Evaluate(null, null);
        Assert(noInvoice.Kind == WorkflowDecisionKind.NoInvoice, "null report -> NoInvoice");
        Assert(noInvoice.Reasons.Count > 0, "NoInvoice has German reason");

        // Valid without warnings => Valid
        var validReport = new CheckReport(CheckStatus.Valid, "KoSIT 1.6.3 · XRechnung 3.0.2", "OK").WithCounts(0, 0, 0);
        WorkflowDecision dValid = ValidationDecisionEvaluator.Evaluate(validReport, new ValidationCriteria());
        Assert(dValid.Kind == WorkflowDecisionKind.Valid, "clean valid -> Valid");

        // Valid with warning => ValidWithWarnings, or Invalid when TreatWarningsAsErrors
        var warnFindings = new ValidationFinding[] {
            new ValidationFinding("BR-DE-15", "warning", "Warnung", "/Invoice[1]", "XML-Regeln")
        };
        var warnReport = new CheckReport(CheckStatus.Valid, "KoSIT 1.6.3", "Warnungen", null, warnFindings, false).WithCounts(0, 1, 0);
        var warnCriteria = new ValidationCriteria();
        WorkflowDecision dWarn = ValidationDecisionEvaluator.Evaluate(warnReport, warnCriteria);
        Assert(dWarn.Kind == WorkflowDecisionKind.ValidWithWarnings, "warning -> ValidWithWarnings");
        warnCriteria.TreatWarningsAsErrors = true;
        WorkflowDecision dWarnErr = ValidationDecisionEvaluator.Evaluate(warnReport, warnCriteria);
        Assert(dWarnErr.Kind == WorkflowDecisionKind.Invalid, "warning with TreatWarningsAsErrors -> Invalid");
        Assert(warnReport.Status == CheckStatus.Valid && warnReport.WarningCount == 1, "report not mutated by warning criterion");

        // Invalid with single ignorable error => Valid when ignored, original report immutable!
        var errFindings = new ValidationFinding[] {
            new ValidationFinding("BR-DE-15", "error", "Käuferreferenz fehlt", "/Invoice[1]", "XML-Regeln")
        };
        var errReport = new CheckReport(CheckStatus.Invalid, "KoSIT 1.6.3", "Fehler", null, errFindings, false).WithCounts(1, 0, 0);
        var ignoreCriteria = new ValidationCriteria();
        ignoreCriteria.IgnoredRuleIds.Add("br-de-15");
        WorkflowDecision dIgnored = ValidationDecisionEvaluator.Evaluate(errReport, ignoreCriteria);
        Assert(dIgnored.Kind == WorkflowDecisionKind.Valid, "all errors ignored -> Valid");
        Assert(dIgnored.IgnoredFindingCount == 1, "IgnoredFindingCount == 1");
        Assert(dIgnored.EffectiveErrorCount == 0, "EffectiveErrorCount == 0");
        // Check strict immutability of CheckReport
        Assert(errReport.Status == CheckStatus.Invalid, "CheckReport.Status immutable");
        Assert(errReport.ErrorCount == 1, "CheckReport.ErrorCount immutable");
        Assert(errReport.Findings.Count == 1, "CheckReport.Findings immutable");

        // Basic profile (MINIMUM / BASIC WL / BASIC)
        var basicReport = new CheckReport(CheckStatus.Valid, "FeRD ZUGFeRD 2.5.2 / Factur-X 1.09.2 · MINIMUM", "OK").WithCounts(0, 0, 0);
        Assert(ValidationDecisionEvaluator.Evaluate(basicReport, new ValidationCriteria()).Kind == WorkflowDecisionKind.Valid, "basic allowed by default");
        var basicStrict = new ValidationCriteria();
        basicStrict.TreatBasicProfilesAsErrors = true;
        WorkflowDecision dBasicStrict = ValidationDecisionEvaluator.Evaluate(basicReport, basicStrict);
        Assert(dBasicStrict.Kind == WorkflowDecisionKind.Invalid && dBasicStrict.IsBasicProfile, "basic rejected when criterion set");

        // Unsupported profile
        var unsupReport = new CheckReport(CheckStatus.Technical, "ZUGFeRD 1.0", "ZUGFeRD 1.0 erkannt. Veraltetes Profil.");
        Assert(ValidationDecisionEvaluator.Evaluate(unsupReport, new ValidationCriteria()).Kind == WorkflowDecisionKind.NotValidatable, "unsupported default -> NotValidatable");
        var unsupStrict = new ValidationCriteria();
        unsupStrict.TreatUnsupportedAsErrors = true;
        Assert(ValidationDecisionEvaluator.Evaluate(unsupReport, unsupStrict).Kind == WorkflowDecisionKind.Invalid, "unsupported strict -> Invalid");

        // Valid report mentioning "nicht unterstützt" in Details must NOT flip to Invalid
        var validWithText = new CheckReport(CheckStatus.Valid, "KoSIT 1.6.3 · XRechnung 3.0.2", "Hinweis: Option XYZ wird nicht unterstützt.");
        WorkflowDecision dValidText = ValidationDecisionEvaluator.Evaluate(validWithText, unsupStrict);
        Assert(dValidText.Kind == WorkflowDecisionKind.Valid && !dValidText.IsUnsupportedProfile,
            "Valid report details containing 'nicht unterstützt' must not trigger unsupported override");

        // Container failure stays Invalid even if no XML error finding exists
        var containerFail = new CheckReport(CheckStatus.Invalid, "ZUGFeRD / Factur-X", "Container ungültig.")
            .WithContainerStatus(CheckStatus.Invalid);
        Assert(ValidationDecisionEvaluator.Evaluate(containerFail, ignoreCriteria).Kind == WorkflowDecisionKind.Invalid, "container fail stays Invalid");

        Console.WriteLine("ValidationDecisionEvaluator checks passed (all kinds, ignored rules, immutability, basic/unsupported/container).");
    }

    private static void TestPlaceholders() {
        Assert(InvoicePlaceholders.All.Count >= 25, "catalog populated");
        var groups = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 0; i < InvoicePlaceholders.All.Count; i++) {
            groups.Add(InvoicePlaceholders.All[i].Group);
        }
        Assert(groups.Contains("Rechnung") && groups.Contains("Anlage") && groups.Contains("E-Mail") && groups.Contains("Ordnerebene"),
            "all 4 catalog groups present");

        PlaceholderContext ctx = InvoicePlaceholders.CreateSampleContext();
        string[] segs = InvoicePlaceholders.ResolveSubFolderSegments("{Jahr}/{Quartal}/{Monat}/{Lieferant}", ctx);
        Assert(segs.Length == 4 && segs[0] == "2026" && segs[1] == "Q4" && segs[2] == "12" && segs[3] == "Muster Lieferant GmbH",
            "subfolder resolution");

        // Control chars, format chars (RLO), lone surrogate, and separators in VALUES are sanitized
        var dirty = new PlaceholderContext();
        dirty.SellerName = "ACME/..\\GmbH\u202E\u0007\uD800";
        dirty.InvoiceNumber = "RE:2026*01?";
        dirty.InvoiceDateIso = "04.12.2026";
        string[] dirtySegs = InvoicePlaceholders.ResolveSubFolderSegments("{Jahr}/{Lieferant}", dirty);
        Assert(dirtySegs.Length == 2, "value separators must not create extra folder levels");
        Assert(!dirtySegs[1].Contains("..") && !dirtySegs[1].Contains("/") && !dirtySegs[1].Contains("\\") && !dirtySegs[1].Contains("\u202E"),
            "unsafe characters stripped from segment");

        string stem = InvoicePlaceholders.ResolveFileStem("{Rechnungsdatum}_{Lieferant}_{Rechnungsnummer}", dirty, "fallback.xml");
        Assert(stem.StartsWith("2026-12-04_", StringComparison.Ordinal) && !stem.Contains(":") && !stem.Contains("*") && !stem.Contains("?"),
            "file stem sanitized and date normalized");

        // Reserved Windows device names neutralized (including space before dot and COM0/LPT0)
        string[] reservedNames = new string[] { "CON", "prn", "AUX", "nul", "COM0", "COM1", "com9", "LPT0", "LPT1", "lpt9", "NUL.txt", "CON .test", "NUL   " };
        for (int i = 0; i < reservedNames.Length; i++) {
            var rCtx = new PlaceholderContext();
            rCtx.SellerName = reservedNames[i];
            string rStem = InvoicePlaceholders.ResolveFileStem("{Lieferant}", rCtx, "fallback.xml");
            string rawTrim = reservedNames[i].Trim();
            Assert(!rStem.Equals(rawTrim, StringComparison.OrdinalIgnoreCase) &&
                   !rStem.StartsWith(rawTrim + ".", StringComparison.OrdinalIgnoreCase),
                "reserved name neutralized: " + reservedNames[i] + " -> " + rStem);
            if (reservedNames[i] == "CON .test") {
                Assert(rStem.StartsWith("_", StringComparison.Ordinal), "CON .test must be prefixed: " + rStem);
            }
        }

        // Drive root baseFolder preserves trailing backslash (never becomes drive-relative C:2026)
        string rootTarget = InvoicePlaceholders.BuildPreview(@"C:\", "{Jahr}", "{Rechnungsnummer}", ".xml", ctx);
        Assert(rootTarget == @"C:\2026\RE-2026-0042.xml", "drive root target must stay rooted: " + rootTarget);
        string rootFlatTarget = InvoicePlaceholders.BuildPreview(@"C:\", "", "{Rechnungsnummer}", ".xml", ctx);
        Assert(rootFlatTarget == @"C:\RE-2026-0042.xml", "drive root flat target must stay rooted: " + rootFlatTarget);
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.BuildPreview("C:relative", "{Jahr}", "{Rechnungsnummer}", ".xml", ctx);
        }, "block drive-relative baseFolder");
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.BuildPreview(@"\rootrelative", "{Jahr}", "{Rechnungsnummer}", ".xml", ctx);
        }, "block root-relative baseFolder");

        // Block traversal, rooted, UNC, depth > 6
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.ResolveSubFolderSegments("../escape", ctx);
        }, "block .. traversal");
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.ResolveSubFolderSegments("a/../b", ctx);
        }, "block nested .. traversal");
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.ResolveSubFolderSegments(@"C:\Windows", ctx);
        }, "block rooted drive path");
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.ResolveSubFolderSegments(@"\\server\share\dir", ctx);
        }, "block UNC subfolder");
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.ResolveSubFolderSegments("/abs/path", ctx);
        }, "block leading slash");
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.ResolveSubFolderSegments("a/b/c/d/e/f/g", ctx);
        }, "block depth > 6");
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.ResolveTargetPath(@"\\server\share", "", "{Lieferant}", ".xml", ctx, "x.xml");
        }, "block UNC baseFolder");

        // Max path length 245 enforced
        string longBase = @"C:\Base\" + new string('x', 235);
        AssertThrows<PathTooLongException>(delegate {
            InvoicePlaceholders.ResolveTargetPath(longBase, "sub", "{Lieferant}", ".xml", ctx, "x.xml");
        }, "enforce max path 245");

        // Collision numbering (2)..(1000) and exhaustion
        string baseDir = @"C:\AblageTest";
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        string first = InvoicePlaceholders.ResolveTargetPath(baseDir, "{Jahr}", "{Rechnungsnummer}", ".xml", ctx, "a.xml", delegate(string p) {
            return taken.Contains(p);
        });
        Assert(first == @"C:\AblageTest\2026\RE-2026-0042.xml", "first target path");
        taken.Add(first);
        string second = InvoicePlaceholders.ResolveTargetPath(baseDir, "{Jahr}", "{Rechnungsnummer}", ".xml", ctx, "a.xml", delegate(string p) {
            return taken.Contains(p);
        });
        Assert(second == @"C:\AblageTest\2026\RE-2026-0042 (2).xml", "collision (2)");

        // Exhaust all 2..1000 -> throws IOException
        AssertThrows<IOException>(delegate {
            InvoicePlaceholders.ResolveTargetPath(baseDir, "{Jahr}", "{Rechnungsnummer}", ".xml", ctx, "a.xml", delegate(string p) {
                return true;
            });
        }, "exhausted collisions > 1000");

        // BuildPreview never hits disk and formats cleanly
        string preview = InvoicePlaceholders.BuildPreview(baseDir, "{Jahr}/{Monat}", "{Rechnungsdatum}_{Rechnungsnummer}", ".pdf", null);
        Assert(preview == @"C:\AblageTest\2026\12\2026-12-04_RE-2026-0042.pdf", "BuildPreview with sample context: " + preview);

        // Real surrogate pair preserved; lone surrogate blocked in pattern
        AssertThrows<ArgumentException>(delegate {
            InvoicePlaceholders.ResolveSubFolderSegments("bad\uD800seg", ctx);
        }, "block lone surrogate in pattern");

        // Reparse point (junction) blocked in ResolveTargetPath when targeting disk
        if (Environment.OSVersion.Platform == PlatformID.Win32NT) {
            string rpRoot = Path.Combine(Path.GetTempPath(), "belegvisier-wf-rp-" + Guid.NewGuid().ToString("N"));
            string realTarget = Path.Combine(rpRoot, "real");
            string junction = Path.Combine(rpRoot, "link");
            Directory.CreateDirectory(realTarget);
            try {
                var psi = new System.Diagnostics.ProcessStartInfo("cmd.exe", "/c mklink /J \"" + junction + "\" \"" + realTarget + "\"");
                psi.CreateNoWindow = true;
                psi.UseShellExecute = false;
                using (var proc = System.Diagnostics.Process.Start(psi)) {
                    proc.WaitForExit(5000);
                    if (proc.ExitCode == 0 && Directory.Exists(junction)) {
                        AssertThrows<IOException>(delegate {
                            InvoicePlaceholders.ResolveTargetPath(junction, "", "{Rechnungsnummer}", ".xml", ctx, "a.xml");
                        }, "block reparse point baseFolder");
                        AssertThrows<IOException>(delegate {
                            InvoicePlaceholders.ResolveTargetPath(rpRoot, "link", "{Rechnungsnummer}", ".xml", ctx, "a.xml");
                        }, "block reparse point subfolder");
                    }
                }
            } finally {
                if (Directory.Exists(junction)) {
                    try { Directory.Delete(junction, false); } catch (IOException) { }
                }
                if (Directory.Exists(rpRoot)) {
                    try { Directory.Delete(rpRoot, true); } catch (IOException) { }
                }
            }
        }

        Console.WriteLine("InvoicePlaceholders checks passed (catalog, sanitization, reserved names, traversal/UNC/depth/length, drive root, reparse, collisions, preview).");
    }

    private static void TestProcessingLog() {
        string tempDir = Path.Combine(Path.GetTempPath(), "belegvisier-wf-log-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        try {
            string logPath = Path.Combine(tempDir, "processing-log.json");
            Assert(ProcessingLogStore.Load(logPath).Count == 0, "missing log returns empty list");

            for (int i = 1; i <= 520; i++) {
                var entry = new ProcessingLogEntry();
                entry.Action = "Validate";
                entry.Outcome = "Valid";
                entry.Mailbox = "test@beispiel.invalid";
                entry.InvoiceNumber = "RE-" + i;
                entry.Details = "Synthetischer Eintrag " + i;
                ProcessingLogStore.Append(entry, logPath);
            }

            List<ProcessingLogEntry> entries = ProcessingLogStore.Load(logPath);
            Assert(entries.Count == ProcessingLogStore.MaxEntries, "ring buffer capped at 500");
            Assert(entries[0].InvoiceNumber == "RE-21", "oldest entries evicted (expected RE-21, got " + entries[0].InvoiceNumber + ")");
            Assert(entries[entries.Count - 1].InvoiceNumber == "RE-520", "newest entry retained");

            ProcessingLogStore.Clear(logPath);
            Assert(ProcessingLogStore.Load(logPath).Count == 0, "clear removes all entries");
            Assert(!File.Exists(logPath), "clear removes file");
        } finally {
            Directory.Delete(tempDir, true);
        }
        Console.WriteLine("ProcessingLogStore checks passed (500-entry ring buffer cap, reload, clear).");
    }

    private static void TestOutgoingCheckConfig() {
        string tempDir = Path.Combine(Path.GetTempPath(), "belegvisier-wf-out-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        try {
            string path = Path.Combine(tempDir, "settings.json");
            // Backward compatibility: JSON without OutgoingCheckMode defaults to 0 (Off).
            File.WriteAllText(path, "{\"SchemaVersion\":1,\"DatevAddress\":\"\",\"ExpertMode\":false}");
            WorkflowSettings legacy = WorkflowConfigStore.Load(path);
            Assert(legacy.OutgoingCheckMode == WorkflowSettings.OutgoingCheckOff, "missing OutgoingCheckMode defaults to Off");

            legacy.OutgoingCheckMode = WorkflowSettings.OutgoingCheckOnErrorsAndWarnings;
            WorkflowConfigStore.Save(legacy, path);
            WorkflowSettings reloaded = WorkflowConfigStore.Load(path);
            Assert(reloaded.OutgoingCheckMode == WorkflowSettings.OutgoingCheckOnErrorsAndWarnings, "OutgoingCheckMode persists across save/load");

            reloaded.OutgoingCheckMode = 99;
            reloaded.EnsureDefaults();
            Assert(reloaded.OutgoingCheckMode == WorkflowSettings.OutgoingCheckOff, "out-of-range OutgoingCheckMode clamped to Off");
        } finally {
            Directory.Delete(tempDir, true);
        }
        Console.WriteLine("OutgoingCheckMode config checks passed (default Off, persistence, clamping).");
    }

    private static void TestPdfPostProcessor() {
        string tempDir = Path.Combine(Path.GetTempPath(), "belegvisier-pdfpp-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        try {
            string reportPdfA = Path.Combine(tempDir, "report_pdfa2b.pdf");
            var report = new CheckReport(
                CheckStatus.Invalid,
                "XRechnung 3.0 (Synthetischer Test)",
                "Synthetischer Befund für PDF/A-2b-Prüflauf.",
                "1 Fehler, 1 Warnung",
                new ValidationFinding[] {
                    new ValidationFinding("BR-CO-16", "error", "Gesamtbetrag stimmt nicht.", "/Invoice/LegalMonetaryTotal", "EN 16931"),
                    new ValidationFinding("BR-DE-15", "warning", "Leitweg-ID prüfen.", "/Invoice/BuyerReference", "XRechnung")
                },
                false).WithCounts(1, 1, 0);
            var metadata = new List<KeyValuePair<string, string>> {
                new KeyValuePair<string, string>("Datei", "Synthetisch.xml"),
                new KeyValuePair<string, string>("SHA-256 (Original)", "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef")
            };
            var overview = ValidationOverview.Create(report, false);
            PdfPostProcessor.WriteValidationReportPdfA2b(reportPdfA, report, metadata, overview, false);
            byte[] pdfABytes = File.ReadAllBytes(reportPdfA);
            Assert(pdfABytes.Length > 1000 && System.Text.Encoding.ASCII.GetString(pdfABytes, 0, 5) == "%PDF-", "PDF/A-2b output is valid PDF");
            string pdfAText = System.Text.Encoding.Latin1.GetString(pdfABytes);
            Assert(pdfAText.Contains("pdfaid:part>2<") && pdfAText.Contains("pdfaid:conformance>B<"), "PDF/A-2b XMP markers present");
            Assert(pdfAText.Contains("/GTS_PDFA1") && pdfAText.Contains("sRGB IEC61966-2.1"), "PDF/A-2b OutputIntent present");

            // Embed 2 attachments byte-identically (duplicate filename check included).
            byte[] attXml = System.Text.Encoding.UTF8.GetBytes("<Invoice><ID>RE-TEST-1</ID></Invoice>");
            byte[] attTxt = System.Text.Encoding.UTF8.GetBytes("Begleitnotiz ohne echte Daten.");
            string embeddedPdf = Path.Combine(tempDir, "mail_embedded.pdf");
            PdfPostProcessor.EmbedAttachmentsToFile(reportPdfA, embeddedPdf, new List<PdfAttachmentInput> {
                new PdfAttachmentInput { FileName = "rechnung.xml", Bytes = attXml },
                new PdfAttachmentInput { FileName = "rechnung.xml", Bytes = attTxt }
            });

            using (UglyToad.PdfPig.PdfDocument parsed = UglyToad.PdfPig.PdfDocument.Open(embeddedPdf)) {
                IReadOnlyList<UglyToad.PdfPig.Content.EmbeddedFile> embeddedFiles;
                Assert(parsed.Advanced.TryGetEmbeddedFiles(out embeddedFiles), "expected embedded files dictionary");
                Assert(embeddedFiles.Count == 2, "expected 2 embedded files, got " + embeddedFiles.Count);
                byte[] found1 = null, found2 = null;
                foreach (var ef in embeddedFiles) {
                    byte[] data = ef.Bytes.ToArray();
                    if (ef.Name == "rechnung.xml") found1 = data;
                    else if (ef.Name == "rechnung (2).xml") found2 = data;
                }
                Assert(found1 != null && System.Linq.Enumerable.SequenceEqual(found1, attXml), "first attachment bytes match exactly");
                Assert(found2 != null && System.Linq.Enumerable.SequenceEqual(found2, attTxt), "duplicate filename disambiguated & bytes match");
            }

            // No overwrite allowed.
            bool overwriteBlocked = false;
            try {
                PdfPostProcessor.EmbedAttachmentsToFile(reportPdfA, embeddedPdf, new List<PdfAttachmentInput> {
                    new PdfAttachmentInput { FileName = "a.txt", Bytes = attTxt }
                });
            } catch (IOException) { overwriteBlocked = true; }
            Assert(overwriteBlocked, "existing target file must not be overwritten");

            // Enforce > 32 file limit.
            var tooMany = new List<PdfAttachmentInput>();
            for (int i = 0; i < 33; i++) tooMany.Add(new PdfAttachmentInput { FileName = "f" + i + ".txt", Bytes = new byte[] { 1 } });
            bool limitBlocked = false;
            try {
                PdfPostProcessor.EmbedAttachmentsToFile(reportPdfA, Path.Combine(tempDir, "too_many.pdf"), tooMany);
            } catch (InvalidDataException) { limitBlocked = true; }
            Assert(limitBlocked, "max 32 embedded files enforced");

            // Enforce > 20 MiB single file limit.
            bool sizeBlocked = false;
            try {
                PdfPostProcessor.EmbedAttachmentsToFile(reportPdfA, Path.Combine(tempDir, "too_big.pdf"), new List<PdfAttachmentInput> {
                    new PdfAttachmentInput { FileName = "big.bin", Bytes = new byte[PdfPostProcessor.MaxSingleFileBytes + 1] }
                });
            } catch (InvalidDataException) { sizeBlocked = true; }
            Assert(sizeBlocked, "max 20 MiB single attachment enforced");

            // Reject UNC paths.
            bool uncBlocked = false;
            try {
                PdfPostProcessor.EmbedAttachmentsToFile(@"\\server\share\a.pdf", Path.Combine(tempDir, "unc.pdf"), null);
            } catch (IOException) { uncBlocked = true; }
            Assert(uncBlocked, "UNC source path rejected");
        } finally {
            Directory.Delete(tempDir, true);
        }
        Console.WriteLine("PdfPostProcessor checks passed (PDF/A-2b XMP+OutputIntent, byte-identical embedding, duplicate names, limits, no overwrite, UNC).");
    }

    internal static void Run() {
        TestConfigRoundtripAndSafety();
        TestCriteriaEvaluator();
        TestPlaceholders();
        TestProcessingLog();
        TestOutgoingCheckConfig();
        TestPdfPostProcessor();
        Console.WriteLine("All WorkflowCoreTests passed.");
    }
}
