using Microsoft.AspNetCore.Http;
using System.Threading.Tasks;

namespace Excel_Automater.Services
{
    public interface IExcelSplitService
    {
        Task<byte[]> SplitExcelByTeamCodeAsync(IFormFile file);
    }
}
