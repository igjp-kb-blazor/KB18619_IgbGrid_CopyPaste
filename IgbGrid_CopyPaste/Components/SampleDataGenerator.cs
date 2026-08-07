namespace IgbGrid_CopyPaste.Components;

public static class SampleDataGenerator
{
    private static readonly string[] FirstNames =
    [
        "太郎", "花子", "健二", "由紀", "陽翔",
        "咲良", "蓮", "葵", "颯太", "美咲"
    ];

    private static readonly string[] LastNames =
    [
        "佐藤", "鈴木", "高橋", "田中", "渡辺",
        "伊藤", "山本", "中村", "小林", "加藤"
    ];

    private static readonly string[] Countries =
    [
        "日本", "アメリカ", "イギリス", "フランス", "ドイツ",
        "中国", "韓国", "インド", "ブラジル", "オーストラリア"
    ];

    public static List<RowData> GenerateRows(int count)
    {
        List<RowData> rows = new(count);
        for (var i = 0; i < count; i++)
        {
            rows.Add(new()
            {
                ID = $"R{i + 1:D3}",
                FirstName = FirstNames[i % FirstNames.Length],
                LastName = LastNames[(i + 3) % LastNames.Length],
                Country = Countries[(i + 7) % Countries.Length]
            });
        }

        return rows;
    }
}
