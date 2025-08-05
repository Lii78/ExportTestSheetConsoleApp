using System;
using System.Data;
using ClosedXML.Excel;

class ExportTestSheet
{
    static void Main()
    {
        using var workbook = new XLWorkbook();

        // ① テスト計画シート
        var planSheet = workbook.Worksheets.Add("テスト計画");
        var planTable = new DataTable();
        planTable.Columns.Add("項目");
        planTable.Columns.Add("内容例");

        planTable.Rows.Add("プロジェクト名", "○○システム開発");
        planTable.Rows.Add("テスト対象範囲", "ログイン機能、検索機能、購入機能 など");
        planTable.Rows.Add("テストタイプ", "単体テスト / 結合テスト / システムテスト / 受け入れテスト");
        planTable.Rows.Add("環境", "本番同等環境、ブラウザ：Chrome/Edge等");
        planTable.Rows.Add("テスト実施者", "山田太郎、佐藤花子など");
        planTable.Rows.Add("実施期間", "2025/08/10 ～ 2025/08/31");
        planTable.Rows.Add("想定リスク", "スケジュール遅延、仕様変更 等");
        planTable.Rows.Add("成果物", "テスト結果報告書、バグ報告書 など");

        planSheet.Cell(1, 1).InsertTable(planTable);

        // ② テスト観点シート
        var viewpointSheet = workbook.Worksheets.Add("テスト観点");
        var viewpointTable = new DataTable();
        viewpointTable.Columns.Add("No.");
        viewpointTable.Columns.Add("観点カテゴリ");
        viewpointTable.Columns.Add("観点内容");

        viewpointTable.Rows.Add(1, "正常系", "入力が正しいとき、期待通りに処理されるか");
        viewpointTable.Rows.Add(2, "異常系", "入力が不正なとき、エラーメッセージが表示されるか");
        viewpointTable.Rows.Add(3, "境界値", "最小値・最大値の境界でも正しく処理されるか");
        viewpointTable.Rows.Add(4, "UI", "レイアウト崩れ、表示内容が適切か");
        viewpointTable.Rows.Add(5, "セキュリティ", "不正アクセス防止、パスワードマスク 等");
        viewpointTable.Rows.Add(6, "パフォーマンス", "処理時間が一定以下か");

        viewpointSheet.Cell(1, 1).InsertTable(viewpointTable);

        // ③ テストケースシート
        var caseSheet = workbook.Worksheets.Add("テストケース");
        var caseTable = new DataTable();
        caseTable.Columns.Add("No.");
        caseTable.Columns.Add("テストID");
        caseTable.Columns.Add("機能名");
        caseTable.Columns.Add("観点カテゴリ");
        caseTable.Columns.Add("テスト内容");
        caseTable.Columns.Add("期待結果");
        caseTable.Columns.Add("入力データ");
        caseTable.Columns.Add("優先度");
        caseTable.Columns.Add("担当者");
        caseTable.Columns.Add("結果");
        caseTable.Columns.Add("備考");

        caseTable.Rows.Add(1, "TC001", "ログイン", "正常系", "正しいID/パスでログイン", "マイページに遷移", "ID: test / PW: test123", "高", "山田", "PASS", "");
        caseTable.Rows.Add(2, "TC002", "ログイン", "異常系", "空のパスワードでログイン", "エラー表示", "ID: test / PW: \"\"", "高", "山田", "FAIL", "パスワードのバリデーションに不備");
        caseTable.Rows.Add(3, "TC003", "検索", "境界値", "100文字のキーワードで検索", "結果が表示される", "キーワード: \"A\"*100", "中", "佐藤", "", "");

        caseSheet.Cell(1, 1).InsertTable(caseTable);

        // 保存
        string filePath = "C:\\Users\\Owner\\source\\repos\\ExportTestSheetConsoleApp\\テスト計画_観点_ケース.xlsx";
        workbook.SaveAs(filePath);
        Console.WriteLine($"Excelファイルを出力しました: {filePath}");
    }
}
