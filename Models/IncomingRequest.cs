namespace xtools_dev_sharepointmiddleware.Models
{
    public class IncomingRequest
    {
        public string Method { get; set; } = string.Empty;
        public string SharepointTableName { get; set; } = string.Empty;
        public bool AdditionalOptions { get; set; }
        public string? AdditionalUrl { get; set; }
    }
}