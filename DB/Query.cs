using Dapper;
using Microsoft.Data.SqlClient;

namespace Migracion.DB
{
    public class Query
    {
        private readonly SqlConnection _con;

        public Query(SqlConnection con)
        {
            _con = con;
        }

        public async Task<IEnumerable<T>> GetDataAsync<T>(string sql, object? param = null)
        {
            if (_con.State != System.Data.ConnectionState.Open)
                await _con.OpenAsync();

            return await _con.QueryAsync<T>(sql, param);
        }

        public async Task<T?> GetOneAsync<T>(string sql, object? param = null)
        {
            if (_con.State != System.Data.ConnectionState.Open)
                await _con.OpenAsync();

            return await _con.QueryFirstOrDefaultAsync<T>(sql, param);
        }
    }
}