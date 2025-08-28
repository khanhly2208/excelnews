using Microsoft.EntityFrameworkCore;
using ExcelAddin.Core.Models;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.Infrastructure.Data;

/// <summary>
/// Database context cho Excel Add-in - tương đương Python database models
/// </summary>
public class ExcelAddinDbContext : DbContext
{
    public ExcelAddinDbContext(DbContextOptions<ExcelAddinDbContext> options) : base(options)
    {
    }

    // DbSets - tương đương Python models
    public DbSet<Project> Projects { get; set; }
    public DbSet<ProjectTask> ProjectTasks { get; set; }
    public DbSet<ProjectDesign> ProjectDesigns { get; set; }
    public DbSet<ProjectCost> ProjectCosts { get; set; }
    public DbSet<Template> Templates { get; set; }

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        base.OnModelCreating(modelBuilder);

        ConfigureProjectEntity(modelBuilder);
        ConfigureProjectTaskEntity(modelBuilder);
        ConfigureProjectDesignEntity(modelBuilder);
        ConfigureProjectCostEntity(modelBuilder);
        ConfigureTemplateEntity(modelBuilder);

        SeedInitialData(modelBuilder);
    }

    private static void ConfigureProjectEntity(ModelBuilder modelBuilder)
    {
        modelBuilder.Entity<Project>(entity =>
        {
            entity.HasKey(e => e.Id);
            entity.Property(e => e.Id).ValueGeneratedOnAdd();

            entity.Property(e => e.Name)
                  .IsRequired()
                  .HasMaxLength(200);

            entity.Property(e => e.Code)
                  .IsRequired()
                  .HasMaxLength(50);

            entity.Property(e => e.Description)
                  .HasMaxLength(500);

            entity.Property(e => e.Owner)
                  .IsRequired()
                  .HasMaxLength(200);

            entity.Property(e => e.Location)
                  .HasMaxLength(200);

            entity.Property(e => e.Area)
                  .HasColumnType("decimal(18,2)");

            entity.Property(e => e.Budget)
                  .HasColumnType("decimal(18,2)");

            entity.Property(e => e.Status)
                  .HasConversion<string>()
                  .HasMaxLength(20);

            entity.Property(e => e.Type)
                  .HasConversion<string>()
                  .HasMaxLength(20);

            entity.Property(e => e.ResponsiblePerson)
                  .HasMaxLength(100);

            entity.Property(e => e.CreatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            entity.Property(e => e.UpdatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            // Indexes
            entity.HasIndex(e => e.Code).IsUnique();
            entity.HasIndex(e => e.Name);
            entity.HasIndex(e => e.Status);

            // Relationships
            entity.HasMany(e => e.Tasks)
                  .WithOne(e => e.Project)
                  .HasForeignKey(e => e.ProjectId)
                  .OnDelete(DeleteBehavior.Cascade);

            entity.HasMany(e => e.Designs)
                  .WithOne(e => e.Project)
                  .HasForeignKey(e => e.ProjectId)
                  .OnDelete(DeleteBehavior.Cascade);

            entity.HasMany(e => e.Costs)
                  .WithOne(e => e.Project)
                  .HasForeignKey(e => e.ProjectId)
                  .OnDelete(DeleteBehavior.Cascade);
        });
    }

    private static void ConfigureProjectTaskEntity(ModelBuilder modelBuilder)
    {
        modelBuilder.Entity<ProjectTask>(entity =>
        {
            entity.HasKey(e => e.Id);
            entity.Property(e => e.Id).ValueGeneratedOnAdd();

            entity.Property(e => e.Name)
                  .IsRequired()
                  .HasMaxLength(200);

            entity.Property(e => e.Description)
                  .HasMaxLength(500);

            entity.Property(e => e.Status)
                  .HasConversion<string>()
                  .HasMaxLength(20);

            entity.Property(e => e.ResponsiblePerson)
                  .HasMaxLength(100);

            entity.Property(e => e.Progress)
                  .HasColumnType("decimal(5,2)");

            entity.Property(e => e.Notes)
                  .HasMaxLength(500);

            entity.Property(e => e.CreatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            entity.Property(e => e.UpdatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            // Indexes
            entity.HasIndex(e => e.ProjectId);
            entity.HasIndex(e => e.Status);
        });
    }

    private static void ConfigureProjectDesignEntity(ModelBuilder modelBuilder)
    {
        modelBuilder.Entity<ProjectDesign>(entity =>
        {
            entity.HasKey(e => e.Id);
            entity.Property(e => e.Id).ValueGeneratedOnAdd();

            entity.Property(e => e.Name)
                  .IsRequired()
                  .HasMaxLength(200);

            entity.Property(e => e.Version)
                  .HasMaxLength(100);

            entity.Property(e => e.Description)
                  .HasMaxLength(500);

            entity.Property(e => e.Status)
                  .HasConversion<string>()
                  .HasMaxLength(20);

            entity.Property(e => e.Designer)
                  .HasMaxLength(100);

            entity.Property(e => e.ApprovedBy)
                  .HasMaxLength(100);

            entity.Property(e => e.FilePath)
                  .HasMaxLength(500);

            entity.Property(e => e.Notes)
                  .HasMaxLength(1000);

            entity.Property(e => e.CreatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            entity.Property(e => e.UpdatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            // Indexes
            entity.HasIndex(e => e.ProjectId);
            entity.HasIndex(e => e.Status);
        });
    }

    private static void ConfigureProjectCostEntity(ModelBuilder modelBuilder)
    {
        modelBuilder.Entity<ProjectCost>(entity =>
        {
            entity.HasKey(e => e.Id);
            entity.Property(e => e.Id).ValueGeneratedOnAdd();

            entity.Property(e => e.Category)
                  .IsRequired()
                  .HasMaxLength(200);

            entity.Property(e => e.Description)
                  .HasMaxLength(500);

            entity.Property(e => e.PlannedAmount)
                  .HasColumnType("decimal(18,2)");

            entity.Property(e => e.ActualAmount)
                  .HasColumnType("decimal(18,2)");

            entity.Property(e => e.Status)
                  .HasConversion<string>()
                  .HasMaxLength(20);

            entity.Property(e => e.ResponsiblePerson)
                  .HasMaxLength(100);

            entity.Property(e => e.Notes)
                  .HasMaxLength(500);

            entity.Property(e => e.CreatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            entity.Property(e => e.UpdatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            // Indexes
            entity.HasIndex(e => e.ProjectId);
            entity.HasIndex(e => e.Category);
            entity.HasIndex(e => e.Status);
        });
    }

    private static void ConfigureTemplateEntity(ModelBuilder modelBuilder)
    {
        modelBuilder.Entity<Template>(entity =>
        {
            entity.HasKey(e => e.Id);
            entity.Property(e => e.Id).ValueGeneratedOnAdd();

            entity.Property(e => e.Name)
                  .IsRequired()
                  .HasMaxLength(100);

            entity.Property(e => e.Description)
                  .HasMaxLength(500);

            entity.Property(e => e.Type)
                  .HasConversion<string>()
                  .HasMaxLength(20);

            entity.Property(e => e.Content)
                  .IsRequired()
                  .HasColumnType("TEXT");

            entity.Property(e => e.CreatedBy)
                  .HasMaxLength(100);

            entity.Property(e => e.CreatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            entity.Property(e => e.UpdatedAt)
                  .HasDefaultValueSql("CURRENT_TIMESTAMP");

            // Indexes
            entity.HasIndex(e => e.Name).IsUnique();
            entity.HasIndex(e => e.Type);
            entity.HasIndex(e => e.IsActive);
        });
    }

    private static void SeedInitialData(ModelBuilder modelBuilder)
    {
        // Seed Templates
        modelBuilder.Entity<Template>().HasData(
            new Template
            {
                Id = 1,
                Name = "Thông tin dự án",
                Description = "Template cho thông tin tổng quan dự án",
                Type = TemplateType.ProjectInfo,
                Content = @"{
                    ""Headers"": [""Thông tin"", ""Chi tiết"", ""Ngày cập nhật"", ""Người phụ trách""],
                    ""SampleData"": [
                        [""Tên dự án"", ""Dự án Example"", ""01/05/2023"", ""Nguyễn Văn A""],
                        [""Mã dự án"", ""PRJ-2023-01"", ""01/05/2023"", ""Trần Thị B""],
                        [""Chủ đầu tư"", ""Công ty ABC"", ""01/05/2023"", ""Lê Văn C""]
                    ],
                    ""Formatting"": {
                        ""TableStyle"": ""TableStyleMedium2"",
                        ""AutoFitColumns"": true
                    }
                }",
                IsActive = true,
                CreatedBy = "System",
                CreatedAt = DateTime.UtcNow,
                UpdatedAt = DateTime.UtcNow
            },
            new Template
            {
                Id = 2,
                Name = "Thiết kế dự án",
                Description = "Template cho thông tin thiết kế dự án",
                Type = TemplateType.ProjectDesign,
                Content = @"{
                    ""Headers"": [""Tên thiết kế"", ""Phiên bản"", ""Người thiết kế"", ""Trạng thái"", ""Ngày thiết kế""],
                    ""SampleData"": [
                        [""Thiết kế tổng thể"", ""v1.0"", ""KTS Nguyễn A"", ""Hoàn thành"", ""15/03/2023""],
                        [""Thiết kế kỹ thuật"", ""v1.0"", ""KS Trần B"", ""Đang thực hiện"", ""20/03/2023""]
                    ],
                    ""Formatting"": {
                        ""TableStyle"": ""TableStyleMedium3"",
                        ""AutoFitColumns"": true
                    }
                }",
                IsActive = true,
                CreatedBy = "System",
                CreatedAt = DateTime.UtcNow,
                UpdatedAt = DateTime.UtcNow
            },
            new Template
            {
                Id = 3,
                Name = "Chi phí dự án",
                Description = "Template cho quản lý chi phí dự án",
                Type = TemplateType.ProjectCost,
                Content = @"{
                    ""Headers"": [""Hạng mục"", ""Chi phí dự kiến"", ""Chi phí thực tế"", ""Chênh lệch"", ""Trạng thái""],
                    ""SampleData"": [
                        [""Vật liệu xây dựng"", ""50000000"", ""52000000"", ""2000000"", ""Vượt dự toán""],
                        [""Nhân công"", ""30000000"", ""28000000"", ""-2000000"", ""Tiết kiệm""]
                    ],
                    ""Formatting"": {
                        ""TableStyle"": ""TableStyleMedium4"",
                        ""AutoFitColumns"": true
                    }
                }",
                IsActive = true,
                CreatedBy = "System",
                CreatedAt = DateTime.UtcNow,
                UpdatedAt = DateTime.UtcNow
            }
        );
    }
}