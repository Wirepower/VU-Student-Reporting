namespace VUSR.SharePoint.Core;

/// <summary>3.0.0 item 14: a tiny relay so screens in any module (WPF or Student Reporting) can say "this training step happened".
/// The Hub sets <see cref="Sink"/> only in Demo mode, so outside Demo mode Fire does nothing. Never throws.</summary>
public static class TrainingHooks
{
    public static Action<string>? Sink { get; set; }
    /// <summary>True while the Hub is in Demo mode (the relay is set). Risky steps are simulated: nothing leaves the PC, no real secrets are read or saved.</summary>
    public static bool DemoActive => Sink is not null;
    /// <summary>Shows a short message (set by the Hub). Used to say what a simulated step would have done.</summary>
    public static Action<string>? Notify { get; set; }
    public static void Say(string text) { try { Notify?.Invoke(text); } catch { /* never break a screen */ } }
    public static void Fire(string key) { try { Sink?.Invoke(key); } catch { /* training must never break a screen */ } }
}

/// <summary>3.0.0 item 14: the Hook training task keys (from tools/training/export_catalogue.py). Screens call TrainingHooks.Fire with one of these.
/// Saved-change hooks (make-up, undelivered, resume, discard, override, link) tick from the save itself, see Training.HookForAction.</summary>
public static class TrainingHook
{
    public const string MineOwnClass = "MyTeachingTimetableclickYourMondayClassToSeeItsDetails";
    public const string MineOtherTeacherClass = "MyTeachingTimetablefindTheClassMarkedAsSomeoneElseTeachingAn";
    public const string OpenRegister = "MyRegistersopenTheAttendanceRegisterForOneOfYourClasses";
    public const string SrPickStudent = "StudentReportingpickOneOfYourBlockGroupsAndAStudent";
    public const string SrUnitsWindow = "StudentReportingpressCheckStudentsUnitsAndReadTheUnitTicks";
    public const string SrEmployerPanel = "StudentReportingopenTheEmployerAndTrainingContractPanelForAS";   // 4.0.0 #27
    public const string SrSummary = "StudentReportingpickAStudentAndReadStudentUnitsAndProfilingW";   // 14 Dec 2026: full-width page right column (Mockup A)
    public const string SrCompletionEmail = "StudentReportinguseAddToCompletionListForSeveralStudentsInSa";   // 4.0.0 #28 #45
    public const string SrProfilingBulk = "StudentReportingtickStudentsMarkedRequiresProfilingAttention";   // 4.0.0 EHA-72
    public const string SrEmployerSubmit = "StudentReportingfillInAnEmployerReportAndPressSubmit";
    public const string SrMakeLea = "StudentReportingmakeAnLeaForAStudent";
    public const string SrFormerStudent = "StudentReportingsearchStudentId9000090AFormerStudentAndPress";   // 3.0.0 AQ
    public const string SrSearchPick = "StudentReportingtypeSampleInSearchStudentThenPickSamSampleFr";   // 14 Dec 2026: Search student pick list (Mockup A)
    public const string SrAppendLep = "StudentReportingaddTheLicensedLepSignOffToTheLeaYouMade";   // 3.0.0 AQ
    public const string ProfilePrint = "BlockGroupStudentProfilesprintOneStudentSProfile";
    public const string CertWeekChange = "CertIiiAndCertIiTimetablesmoveToNextWeekWithTheWeekArrows";
    public const string ThemeChange = "SettingsgeneralchangeTheThemeToDarkThenBackToLight";
    public const string GroupHistory = "GroupManagementopenTeacherHistoryForTheGroup";
    public const string OprLoad = "OutstandingParticipationResultopenThePageAndLoadTheDemoRepor";
    public const string OprDraft = "OutstandingParticipationResultmakeAnEmailDraftForOneTeacher";
    public const string OprFirstAid = "OutstandingParticipationResultfirstAidopenTheFirstAidTabAndP";   // 4.0.0 EHA-81
    public const string OprAssignTeacher = "OutstandingParticipationResultsettingsinSettingsBlockGroupOv";   // 4.0.0 EHA-82
    public const string OprWholeGroupTeacher = "OutstandingParticipationResultsettingschooseWholeBlockGroupI";   // 5.0.0 EHA-92
    public const string OprSavedFilters = "OutstandingParticipationResultsetTwoFiltersThenOpenSavedFilt";   // 6.0.0 EHA-101
    public const string AtsApprove = "AuthorityToSitApplicationsapproveADemoApplication";
    public const string AtsEmailPdf = "AuthorityToSitApplicationsemailAPdfToAStudent";
    public const string ResitAdd = "ResitAssessmentsaddAResitBookingForADemoStudent";
    public const string ResitEdit = "ResitAssessmentseditThatBooking";
    public const string ResitExport = "ResitAssessmentsexportTheResitListToExcel";
    public const string ResitEmailTeachers = "ResitAssessmentsemailTheTeachersAboutResitNight";
    public const string ExcelBlankTemplate = "ToolsexcelImportAndExportexportABlankTemplate";
    public const string AuditExportWeek = "ToolsauditExportexportTheAuditForOneWeek";
    public const string SrSettingsOpen = "StudentReportingsettingsWindowopenStudentReportingSettingsAn";
    public const string TermGenerateRun = "TermGenerategenerateATermForADemoGroup";
    public const string BookingsMapping = "ResitBookingssetupAndMappingwalkThroughTheMappingScreen";
    public const string LndWeekChange = "LndTimetablemoveToNextWeekAndBackToThisWeek";
    public const string LndExportPdf = "LndTimetableexportTheWeekToPdf";
    public const string ArbMatched = "AssessmentRoomBookingsfindABookingThatWasMatchedFromMicrosof";
    public const string ExemplarEmail = "ResitBookingssettingssendAnExemplarResultsEmail";
}

/// <summary>3.0.0 item 14: Demo mode email. Says what would have happened and stops. Nothing leaves the PC.</summary>
public sealed class DemoMailSender : IMailSender
{
    public static string Text(MailDraft d, bool send) =>
        $"Demo mode: this would {(send ? "send an email" : "create an Outlook draft")} to {(string.IsNullOrWhiteSpace(d.To) ? "(no recipient)" : d.To)}. Nothing leaves the PC.";
    public void Display(MailDraft draft) => TrainingHooks.Say(Text(draft, false));
    public void Send(MailDraft draft) => TrainingHooks.Say(Text(draft, true));
}

/// <summary>3.0.0 item 14: Demo mode never reads or saves real Exemplar logins. The boxes show blank.</summary>
public sealed class DemoSecretStore : ISecretStore
{
    public ExemplarSecrets LoadExemplarSecrets() => new();
    public void SaveExemplarSecrets(ExemplarSecrets secrets) { }
}
