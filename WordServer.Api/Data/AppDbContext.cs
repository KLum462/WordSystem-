using Microsoft.EntityFrameworkCore;
using WordServer.Api.Data.Entities;

namespace WordServer.Api.Data
{
    public class AppDbContext : DbContext
    {
        public AppDbContext(DbContextOptions<AppDbContext> options) : base(options)
        {
        }

        public DbSet<DocumentEntity> Documents => Set<DocumentEntity>();
        public DbSet<TemplateEntity> Templates => Set<TemplateEntity>();
        public DbSet<MetadataEntity> Metadata => Set<MetadataEntity>();
        public DbSet<SettingEntity> Settings => Set<SettingEntity>();
        public DbSet<LogEntryEntity> Logs => Set<LogEntryEntity>();

        // Additional enterprise tables
        public DbSet<UserEntity> Users => Set<UserEntity>();
        public DbSet<DocumentVersionEntity> DocumentVersions => Set<DocumentVersionEntity>();
        public DbSet<TemplateCategoryEntity> TemplateCategories => Set<TemplateCategoryEntity>();
        public DbSet<ProcessingHistoryEntity> ProcessingHistory => Set<ProcessingHistoryEntity>();
        public DbSet<DocumentCommentEntity> DocumentComments => Set<DocumentCommentEntity>();

        protected override void OnModelCreating(ModelBuilder modelBuilder)
        {
            base.OnModelCreating(modelBuilder);

            modelBuilder.Entity<DocumentEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.Property(e => e.Title).IsRequired().HasMaxLength(255);
                entity.Property(e => e.ConcurrencyStamp).IsConcurrencyToken();
                entity.HasIndex(e => e.CreatedAt);
                entity.HasIndex(e => e.UpdatedAt);
            });

            modelBuilder.Entity<TemplateEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.Property(e => e.Name).IsRequired().HasMaxLength(255);
                entity.Property(e => e.ConcurrencyStamp).IsConcurrencyToken();
                entity.HasIndex(e => e.CategoryId);
                entity.HasIndex(e => e.CreatedAt);
                entity.HasOne<TemplateCategoryEntity>()
                    .WithMany()
                    .HasForeignKey(e => e.CategoryId)
                    .OnDelete(DeleteBehavior.SetNull);
            });

            modelBuilder.Entity<MetadataEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.Property(e => e.Author).HasMaxLength(255);
                entity.HasIndex(e => e.DocumentId);
                entity.HasOne<DocumentEntity>()
                    .WithMany()
                    .HasForeignKey(e => e.DocumentId)
                    .OnDelete(DeleteBehavior.Cascade);
            });

            modelBuilder.Entity<SettingEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.HasIndex(e => e.Key).IsUnique();
            });

            modelBuilder.Entity<LogEntryEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.HasIndex(e => e.Timestamp);
            });

            modelBuilder.Entity<UserEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.HasIndex(e => e.Username).IsUnique();
                entity.HasIndex(e => e.ApiKeyPrefix);
                entity.HasIndex(e => e.ApiKeyHash).IsUnique();
            });

            modelBuilder.Entity<DocumentVersionEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.HasIndex(e => new { e.DocumentId, e.VersionNumber }).IsUnique();
                entity.HasOne<DocumentEntity>()
                    .WithMany()
                    .HasForeignKey(e => e.DocumentId)
                    .OnDelete(DeleteBehavior.Cascade);
            });

            modelBuilder.Entity<TemplateCategoryEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.HasIndex(e => e.Name).IsUnique();
            });

            modelBuilder.Entity<ProcessingHistoryEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.HasIndex(e => e.Timestamp);
                entity.HasIndex(e => e.DocumentId);
            });

            modelBuilder.Entity<DocumentCommentEntity>(entity =>
            {
                entity.HasKey(e => e.Id);
                entity.HasIndex(e => e.DocumentId);
                entity.HasIndex(e => new { e.DocumentId, e.EntityType });
            });
        }
    }
}
