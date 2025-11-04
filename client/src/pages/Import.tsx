import { useState, useRef } from "react";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { Upload, FileSpreadsheet, CheckCircle2, ArrowLeft } from "lucide-react";
import { Link, useLocation } from "wouter";
import { useMutation, useQueryClient } from "@tanstack/react-query";
import { apiRequest } from "@/lib/queryClient";
import { useToast } from "@/hooks/use-toast";
import { isUnauthorizedError } from "@/lib/authUtils";
import * as XLSX from "xlsx";
import { type InsertFlashcard } from "@shared/schema";

export default function Import() {
  const [, setLocation] = useLocation();
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [previewData, setPreviewData] = useState<InsertFlashcard[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const queryClient = useQueryClient();
  const { toast } = useToast();

  const importMutation = useMutation({
    mutationFn: async (flashcards: InsertFlashcard[]) => {
      const res = await apiRequest("POST", "/api/flashcards/import", { flashcards });
      return await res.json();
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ["/api/flashcards"] });
      toast({
        title: "匯入成功",
        description: `已成功匯入 ${previewData.length} 張單字卡`,
      });
      setLocation("/");
    },
    onError: (error) => {
      if (isUnauthorizedError(error as Error)) {
        toast({
          title: "未授權",
          description: "您已登出，正在重新登入...",
          variant: "destructive",
        });
        setTimeout(() => {
          window.location.href = "/api/login";
        }, 500);
        return;
      }
      toast({
        title: "匯入失敗",
        description: "處理檔案時發生錯誤，請檢查檔案格式",
        variant: "destructive",
      });
    },
  });

  const handleFileSelect = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setSelectedFile(file);
    setIsProcessing(true);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: "array" });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json<{ [key: string]: string }>(firstSheet, { header: 1 });

        console.log("Excel解析結果:", jsonData);

        const flashcards: InsertFlashcard[] = jsonData
          .map((row: any, index) => {
            if (!Array.isArray(row)) return null;
            if (row.length < 2) return null;

            const word = String(row[0] || "").trim();
            const answer = String(row[1] || "").trim();

            if (!word || !answer) return null;

            return { word, answer };
          })
          .filter((card): card is InsertFlashcard => card !== null);

        console.log(`解析出 ${flashcards.length} 張卡片`);
        setPreviewData(flashcards);
        setIsProcessing(false);
      } catch (error) {
        console.error("Excel解析錯誤:", error);
        toast({
          title: "檔案格式錯誤",
          description: "無法讀取Excel檔案，請確認檔案格式正確",
          variant: "destructive",
        });
        setIsProcessing(false);
        setSelectedFile(null);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleImport = () => {
    if (previewData.length > 0) {
      importMutation.mutate(previewData);
    }
  };

  const handleCancel = () => {
    setSelectedFile(null);
    setPreviewData([]);
    if (fileInputRef.current) {
      fileInputRef.current.value = "";
    }
  };

  return (
    <div className="min-h-screen bg-background">
      <div className="max-w-3xl mx-auto px-4 py-8">
        <div className="mb-6">
          <Link href="/">
            <Button variant="ghost" size="sm" data-testid="button-back">
              <ArrowLeft className="w-4 h-4 mr-2" />
              返回首頁
            </Button>
          </Link>
        </div>

        <div className="space-y-6">
          <div className="space-y-2">
            <h1 className="text-3xl font-bold text-foreground">匯入單字卡</h1>
            <p className="text-muted-foreground">
              從Excel檔案批次匯入單字和答案
            </p>
          </div>

          {!selectedFile ? (
            <>
              <Card>
                <CardContent className="p-0">
                  <label
                    htmlFor="file-upload"
                    className="flex flex-col items-center justify-center min-h-64 cursor-pointer border-2 border-dashed border-border rounded-lg hover-elevate active-elevate-2"
                  >
                    <div className="text-center space-y-4 p-8">
                      <Upload className="w-16 h-16 mx-auto text-muted-foreground" />
                      <div className="space-y-2">
                        <p className="text-lg font-medium text-foreground">
                          拖曳Excel檔案到這裡，或點擊選擇檔案
                        </p>
                        <p className="text-sm text-muted-foreground">
                          支援 .xlsx, .xls 格式
                        </p>
                      </div>
                    </div>
                    <input
                      id="file-upload"
                      ref={fileInputRef}
                      type="file"
                      accept=".xlsx,.xls"
                      onChange={handleFileSelect}
                      className="hidden"
                      data-testid="input-file"
                    />
                  </label>
                </CardContent>
              </Card>

              <Card>
                <CardHeader>
                  <CardTitle className="flex items-center gap-2">
                    <FileSpreadsheet className="w-5 h-5" />
                    檔案格式說明
                  </CardTitle>
                  <CardDescription>
                    請確保Excel檔案符合以下格式
                  </CardDescription>
                </CardHeader>
                <CardContent>
                  <Table>
                    <TableHeader>
                      <TableRow>
                        <TableHead>欄位A - 單字/問題</TableHead>
                        <TableHead>欄位B - 答案/翻譯</TableHead>
                      </TableRow>
                    </TableHeader>
                    <TableBody>
                      <TableRow>
                        <TableCell className="font-medium">Apple</TableCell>
                        <TableCell>蘋果</TableCell>
                      </TableRow>
                      <TableRow>
                        <TableCell className="font-medium">Banana</TableCell>
                        <TableCell>香蕉</TableCell>
                      </TableRow>
                      <TableRow>
                        <TableCell className="font-medium">Cat</TableCell>
                        <TableCell>貓</TableCell>
                      </TableRow>
                    </TableBody>
                  </Table>
                  <p className="text-sm text-muted-foreground mt-4">
                    ※ 第一列可以是標題列，系統會自動識別
                  </p>
                </CardContent>
              </Card>
            </>
          ) : (
            <Card>
              <CardHeader>
                <CardTitle className="flex items-center gap-2">
                  <CheckCircle2 className="w-5 h-5 text-primary" />
                  預覽匯入資料
                </CardTitle>
                <CardDescription>
                  已讀取 {previewData.length} 張單字卡，確認後點擊匯入
                </CardDescription>
              </CardHeader>
              <CardContent className="space-y-4">
                <div className="border rounded-lg max-h-96 overflow-auto">
                  <Table>
                    <TableHeader className="sticky top-0 bg-card">
                      <TableRow>
                        <TableHead className="w-12">#</TableHead>
                        <TableHead>單字/問題</TableHead>
                        <TableHead>答案/翻譯</TableHead>
                      </TableRow>
                    </TableHeader>
                    <TableBody>
                      {previewData.slice(0, 50).map((card, index) => (
                        <TableRow key={index}>
                          <TableCell className="text-muted-foreground">
                            {index + 1}
                          </TableCell>
                          <TableCell className="font-medium">{card.word}</TableCell>
                          <TableCell>{card.answer}</TableCell>
                        </TableRow>
                      ))}
                    </TableBody>
                  </Table>
                  {previewData.length > 50 && (
                    <div className="p-4 text-center text-sm text-muted-foreground border-t">
                      還有 {previewData.length - 50} 張卡片未顯示...
                    </div>
                  )}
                </div>

                <div className="flex gap-3">
                  <Button
                    onClick={handleImport}
                    disabled={importMutation.isPending || isProcessing}
                    className="flex-1"
                    size="lg"
                    data-testid="button-confirm-import"
                  >
                    {importMutation.isPending ? "匯入中..." : "確認匯入"}
                  </Button>
                  <Button
                    variant="outline"
                    onClick={handleCancel}
                    disabled={importMutation.isPending}
                    size="lg"
                    data-testid="button-cancel-import"
                  >
                    取消
                  </Button>
                </div>
              </CardContent>
            </Card>
          )}
        </div>
      </div>
    </div>
  );
}
