namespace MeetingIntelligence.AgentEngine.Infrastructure;

public sealed class AzureTableStorageOptions
{
    public const string Section = "AzureStorage";

    /// <summary>Full Azure Storage connection string or "UseDevelopmentStorage=true" for Azurite.</summary>
    public string ConnectionString { get; set; } = string.Empty;

    /// <summary>Table name created on first use.</summary>
    public string TableName { get; set; } = "MeetingSessions";
}
