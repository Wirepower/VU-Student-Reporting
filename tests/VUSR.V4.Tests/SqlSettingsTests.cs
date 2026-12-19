using Microsoft.Data.SqlClient;
using VUSR.SharePoint.Core;
using Xunit;

namespace VUSR.V4.Tests;

public sealed class SqlSettingsTests
{
    [Fact]
    public void Defaults_TargetElectrotechnologyHubWithWindowsAuthAndVpn()
    {
        var s = new V4SqlSettings();
        Assert.Equal("DEVSQLCENTRAL.AD.VU.EDU.AU", s.Server);
        Assert.Equal(1433, s.Port);
        Assert.Equal("ElectrotechnologyHUB", s.Database);
        Assert.Equal(SqlAuthMode.Windows, s.Authentication);
        Assert.True(s.Encrypt);
        Assert.True(s.TrustServerCertificate);
        Assert.True(s.UsesVpn);
        Assert.Null(s.Validate());
    }

    [Theory]
    [InlineData("ElectrotechnologyReports")]
    [InlineData("electrotechnologyreports")]
    [InlineData("  ELECTROTECHNOLOGYREPORTS  ")]
    public void ElectrotechnologyReports_IsExplicitlyBlockedEverywhere(string v32Db)
    {
        var s = new V4SqlSettings { Database = v32Db };

        Assert.True(V4SqlSettings.IsBlockedV32Database(v32Db));

        var err = s.Validate();
        Assert.NotNull(err);
        Assert.Contains("ElectrotechnologyReports", err);
        Assert.Contains("ElectrotechnologyHUB", err);

        Assert.Throws<InvalidOperationException>(() => s.ConnectionString());
        Assert.Throws<InvalidOperationException>(() => s.ConnectionString(databaseOverride: v32Db));

        var tmp = Path.Combine(Path.GetTempPath(), "vusr-v4-test-" + Guid.NewGuid() + ".json");
        try
        {
            Assert.Throws<InvalidOperationException>(() => s.Save(tmp));
            Assert.False(File.Exists(tmp));
        }
        finally
        {
            if (File.Exists(tmp)) File.Delete(tmp);
        }
    }

    [Fact]
    public void Load_SanitizesBlockedV32DatabaseBackToHub()
    {
        var tmp = Path.Combine(Path.GetTempPath(), "vusr-v4-load-" + Guid.NewGuid() + ".json");
        try
        {
            File.WriteAllText(tmp, "{\"server\":\"MYSRV\",\"port\":1433,\"database\":\"ElectrotechnologyReports\"}");
            var loaded = V4SqlSettings.Load(tmp);
            Assert.Equal("ElectrotechnologyHUB", loaded.Database);
            Assert.Equal("MYSRV", loaded.Server);
        }
        finally
        {
            if (File.Exists(tmp)) File.Delete(tmp);
        }
    }

    [Fact]
    public void Validate_CatchesMissingServerPortDatabaseAndSqlUser()
    {
        Assert.NotNull(new V4SqlSettings { Server = "  " }.Validate());
        Assert.NotNull(new V4SqlSettings { Database = "" }.Validate());
        Assert.NotNull(new V4SqlSettings { Port = -1 }.Validate());
        Assert.NotNull(new V4SqlSettings { Port = 70000 }.Validate());
        Assert.NotNull(new V4SqlSettings { Authentication = SqlAuthMode.SqlLogin, UserName = "" }.Validate());
        Assert.Null(new V4SqlSettings { Authentication = SqlAuthMode.SqlLogin, UserName = "sa" }.Validate());
    }

    [Fact]
    public void ConnectionString_BuildsWindowsAndSqlLoginProperly()
    {
        var win = new V4SqlSettings();
        var winCs = new SqlConnectionStringBuilder(win.ConnectionString());
        Assert.Equal("DEVSQLCENTRAL.AD.VU.EDU.AU,1433", winCs.DataSource);
        Assert.Equal("ElectrotechnologyHUB", winCs.InitialCatalog);
        Assert.True(winCs.IntegratedSecurity);
        Assert.True(winCs.Encrypt);
        Assert.True(winCs.TrustServerCertificate);

        var sql = new V4SqlSettings
        {
            Server = "SQL01\\SQLEXPRESS",
            Port = 1433,
            Database = "ElectrotechnologyHUB",
            Authentication = SqlAuthMode.SqlLogin,
            UserName = "hub_reader"
        };
        var sqlCs = new SqlConnectionStringBuilder(sql.ConnectionString("Secret#1"));
        Assert.Equal("SQL01\\SQLEXPRESS", sqlCs.DataSource);
        Assert.False(sqlCs.IntegratedSecurity);
        Assert.Equal("hub_reader", sqlCs.UserID);
        Assert.Equal("Secret#1", sqlCs.Password);
    }

    [Fact]
    public void SaveAndLoad_RoundTripPreservesAllSettings()
    {
        var tmp = Path.Combine(Path.GetTempPath(), "vusr-v4-rt-" + Guid.NewGuid() + ".json");
        try
        {
            var orig = new V4SqlSettings
            {
                Server = "SQL-CUSTOM.VU.EDU.AU",
                Port = 1434,
                Database = "ElectrotechnologyHUB",
                Authentication = SqlAuthMode.SqlLogin,
                UserName = "sr_user",
                Encrypt = true,
                TrustServerCertificate = false,
                UsesVpn = false
            };
            orig.Save(tmp);

            var loaded = V4SqlSettings.Load(tmp);
            Assert.Equal(orig.Server, loaded.Server);
            Assert.Equal(orig.Port, loaded.Port);
            Assert.Equal(orig.Database, loaded.Database);
            Assert.Equal(orig.Authentication, loaded.Authentication);
            Assert.Equal(orig.UserName, loaded.UserName);
            Assert.Equal(orig.Encrypt, loaded.Encrypt);
            Assert.Equal(orig.TrustServerCertificate, loaded.TrustServerCertificate);
            Assert.Equal(orig.UsesVpn, loaded.UsesVpn);
        }
        finally
        {
            if (File.Exists(tmp)) File.Delete(tmp);
        }
    }
}
