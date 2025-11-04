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
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Upload, FileSpreadsheet, CheckCircle2, ArrowLeft, Plus } from "lucide-react";
import { Link, useLocation } from "wouter";
import { useMutation, useQueryClient, useQuery } from "@tanstack/react-query";
import { apiRequest } from "@/lib/queryClient";
import { useToast } from "@/hooks/use-toast";
import { isUnauthorizedError } from "@/lib/authUtils";
import * as XLSX from "xlsx";
import { type InsertFlashcard, type Deck } from "@shared/schema";

export default function Import() {
  const [, setLocation] = useLocation();
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [previewData, setPreviewData] = useState<InsertFlashcard[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [selectedDeck, setSelectedDeck] = useState<string | null>(null);
  const [newDeckName, setNewDeckName] = useState("");
  const [isCreatingDeck, setIsCreatingDeck] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const queryClient = useQueryClient();
  const { toast } = useToast();

  const { data: decks } = useQuery<Deck[]>({
    queryKey: ["/api/decks"],
  });

  const createDeckMutation = useMutation({
    mutationFn: async (name: string) => {
      const res = await apiRequest("POST", "/api/decks", { name });
      return await res.json();
    },
    onSuccess: (newDeck) => {
      queryClient.invalidateQueries({ queryKey: ["/api/decks"] });
      setSelectedDeck(newDeck.id);
      setIsCreatingDeck(false);
      setNewDeckName("");
      toast({
        title: "成功",
        description: "已創建新卡片組",
      });
    },
    onError: () => {
      toast({
        title: "錯誤",
        description: "創建卡片組失敗",
        variant: "destructive",
      });
    },
  });

  const importMutation = useMutation({
    mutationFn: async ({ flashcards, deckId }: { flashcards: InsertFlashcard[], deckId?: string | null }) => {
      const flashcardsWithDeck = flashcards.map(fc => ({
        ...fc,
        deckId: deckId || undefined
      }));
      const res = await apiRequest("POST", "/api/flashcards/import", { flashcards: flashcardsWithDeck });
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
      importMutation.mutate({ flashcards: previewData, deckId: selectedDeck });
    }
  };

  const handleCreateDeck = () => {
    if (newDeckName.trim()) {
      createDeckMutation.mutate(newDeckName.trim());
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

                {/* Deck Selection */}
                <div className="space-y-3 border-t pt-4">
                  <Label>選擇卡片組（可選）</Label>
                  {!isCreatingDeck ? (
                    <div className="flex gap-2">
                      <Select value={selectedDeck || "none"} onValueChange={(value) => setSelectedDeck(value === "none" ? null : value)}>
                        <SelectTrigger data-testid="select-deck">
                          <SelectValue placeholder="選擇卡片組或不分組" />
                        </SelectTrigger>
                        <SelectContent>
                          <SelectItem value="none">不分組</SelectItem>
                          {decks?.map((deck) => (
                            <SelectItem key={deck.id} value={deck.id}>{deck.name}</SelectItem>
                          ))}
                        </SelectContent>
                      </Select>
                      <Button
                        type="button"
                        variant="outline"
                        onClick={() => setIsCreatingDeck(true)}
                        data-testid="button-new-deck"
                      >
                        <Plus className="w-4 h-4 mr-2" />
                        新增
                      </Button>
                    </div>
                  ) : (
                    <div className="flex gap-2">
                      <Input
                        placeholder="輸入新卡片組名稱（例如：單字、句型）"
                        value={newDeckName}
                        onChange={(e) => setNewDeckName(e.target.value)}
                        onKeyDown={(e) => e.key === "Enter" && handleCreateDeck()}
                        data-testid="input-new-deck"
                      />
                      <Button
                        type="button"
                        onClick={handleCreateDeck}
                        disabled={!newDeckName.trim() || createDeckMutation.isPending}
                        data-testid="button-create-deck"
                      >
                        創建
                      </Button>
                      <Button
                        type="button"
                        variant="outline"
                        onClick={() => {
                          setIsCreatingDeck(false);
                          setNewDeckName("");
                        }}
                      >
                        取消
                      </Button>
                    </div>
                  )}
                  <p className="text-xs text-muted-foreground">
                    卡片組可以幫助您分類管理不同類型的學習內容
                  </p>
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
