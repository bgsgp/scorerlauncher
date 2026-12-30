using Microsoft.EntityFrameworkCore;

namespace scorerlauncher;

public class ScoreContext : DbContext
{
    public DbSet<OperatorAccount> Operators => Set<OperatorAccount>();

    public string DbPath { get; }

    public ScoreContext()
    {
        string dataDirectory = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "ScoreLauncher");
        Directory.CreateDirectory(dataDirectory);
        DbPath = Path.Combine(dataDirectory, "operators.db");

        string legacyDbPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "operators.db");
        if (!File.Exists(DbPath) && File.Exists(legacyDbPath))
        {
            try
            {
                File.Copy(legacyDbPath, DbPath, overwrite: false);
            }
            catch (IOException)
            {
            }
        }
    }

    protected override void OnConfiguring(DbContextOptionsBuilder options)
        => options.UseSqlite($"Data Source={DbPath}");

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        modelBuilder.Entity<OperatorAccount>(entity =>
        {
            entity.Property(account => account.Username)
                .IsRequired()
                .HasMaxLength(50);
            entity.Property(account => account.PasswordHash)
                .IsRequired();
            entity.HasIndex(account => account.Username)
                .IsUnique();
        });
    }
}