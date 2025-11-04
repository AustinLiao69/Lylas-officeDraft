import { useQuery, useMutation } from "@tanstack/react-query";
import { Button } from "@/components/ui/button";
import { Card, CardContent } from "@/components/ui/card";
import { BookOpen, Upload, Sparkles, LogOut, Trash2, Brain, Plus, FolderOpen } from "lucide-react";
import { Link } from "wouter";
import { type Flashcard, type Deck } from "@shared/schema";
import { useAuth } from "@/hooks/useAuth";
import { useToast } from "@/hooks/use-toast";
import { queryClient, apiRequest } from "@/lib/queryClient";
import { isUnauthorizedError } from "@/lib/authUtils";
import { useState } from "react";
import { Input } from "@/components/ui/input";
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
  AlertDialogTrigger,
} from "@/components/ui/alert-dialog";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
  DialogTrigger,
} from "@/components/ui/dialog";

export default function Home() {
  const { user } = useAuth();
  const { toast } = useToast();
  const [newDeckName, setNewDeckName] = useState("");
  const [isCreateDeckDialogOpen, setIsCreateDeckDialogOpen] = useState(false);

  const { data: flashcards, isLoading } = useQuery<Flashcard[]>({
    queryKey: ["/api/flashcards"],
  });

  const { data: decks } = useQuery<Deck[]>({
    queryKey: ["/api/decks"],
  });

  const { data: wrongAnswersData } = useQuery<any[]>({
    queryKey: ["/api/wrong-answers"],
  });

  const createDeckMutation = useMutation({
    mutationFn: async (name: string) => {
      const res = await apiRequest("POST", "/api/decks", { name });
      return await res.json();
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ["/api/decks"] });
      setNewDeckName("");
      setIsCreateDeckDialogOpen(false);
      toast({
        title: "成功",
        description: "已創建新卡片組",
      });
    },
    onError: (error) => {
      toast({
        title: "錯誤",
        description: "創建卡片組失敗",
        variant: "destructive",
      });
    },
  });

  const deleteAllMutation = useMutation({
    mutationFn: async () => {
      await apiRequest("DELETE", "/api/flashcards");
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ["/api/flashcards"] });
      queryClient.invalidateQueries({ queryKey: ["/api/wrong-answers"] });
      toast({
        title: "成功",
        description: "已清除所有卡片",
      });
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
        title: "錯誤",
        description: "清除卡片失敗",
        variant: "destructive",
      });
    },
  });

  const cardCount = flashcards?.length || 0;
  const wrongCount = wrongAnswersData?.length || 0;

  if (isLoading) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-background">
        <div className="animate-pulse text-muted-foreground">載入中...</div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-background">
      {/* Header with user info and logout */}
      <div className="border-b">
        <div className="max-w-4xl mx-auto px-4 py-4 flex justify-between items-center">
          <div>
            <h1 className="text-xl font-bold">Maliyaw</h1>
            <p className="text-sm text-muted-foreground">一天一點<br />自我改變</p>
          </div>
          <div className="flex items-center gap-4">
            {user && (
              <div className="text-right">
                <p className="text-sm font-medium">{user.email || "使用者"}</p>
              </div>
            )}
            <Button
              variant="outline"
              onClick={() => window.location.href = "/api/logout"}
              data-testid="button-logout"
            >
              <LogOut className="w-4 h-4 mr-2" />
              登出
            </Button>
          </div>
        </div>
      </div>

      <div className="max-w-4xl mx-auto px-4 py-16">
        <div className="text-center space-y-8">
          <div className="space-y-4">
            <div className="flex items-center justify-center">
              <Sparkles className="w-12 h-12 text-primary" />
            </div>
            <h2 className="text-4xl md:text-5xl font-bold text-foreground">
              開始學習
            </h2>
            <p className="text-lg text-muted-foreground max-w-2xl mx-auto">
              透過翻卡學習，有效記憶單字。支援Excel批次匯入和錯題追蹤功能。
            </p>
          </div>

          {cardCount > 0 ? (
            <>
              {/* Decks Section */}
              {decks && decks.length > 0 && (
                <div className="mb-8">
                  <h3 className="text-xl font-semibold mb-4">我的卡片組</h3>
                  <div className="grid gap-4 md:grid-cols-2 lg:grid-cols-3">
                    {decks.map((deck) => {
                      const deckCardCount = flashcards?.filter(fc => fc.deckId === deck.id).length || 0;
                      return (
                        <Card key={deck.id}>
                          <CardContent className="p-6 space-y-3">
                            <div className="flex items-start justify-between">
                              <div>
                                <h4 className="font-semibold text-lg">{deck.name}</h4>
                                <p className="text-sm text-muted-foreground">{deckCardCount} 張卡片</p>
                              </div>
                              <FolderOpen className="w-5 h-5 text-muted-foreground" />
                            </div>
                            <Link href={`/study?deckId=${deck.id}`}>
                              <Button size="sm" className="w-full" data-testid={`button-study-deck-${deck.id}`}>
                                <BookOpen className="w-4 h-4 mr-2" />
                                開始學習
                              </Button>
                            </Link>
                          </CardContent>
                        </Card>
                      );
                    })}
                  </div>
                </div>
              )}

              <Card className="max-w-md mx-auto">
                <CardContent className="p-8 space-y-6">
                  <div className="space-y-2">
                    <p className="text-sm font-medium text-muted-foreground uppercase tracking-wide font-mono">
                      所有卡片
                    </p>
                    <p className="text-3xl font-bold text-foreground" data-testid="text-card-count">
                      {cardCount} 張卡片
                    </p>
                    {wrongCount > 0 && (
                      <p className="text-sm text-destructive">
                        {wrongCount} 題答錯
                      </p>
                    )}
                  </div>

                  <div className="space-y-3">
                    <Link href="/study">
                      <Button size="lg" className="w-full" data-testid="button-start-study">
                        <BookOpen className="w-5 h-5 mr-2" />
                        學習所有卡片
                      </Button>
                    </Link>

                  {wrongCount > 0 && (
                    <Link href="/study/wrong">
                      <Button
                        variant="secondary"
                        size="lg"
                        className="w-full"
                        data-testid="button-study-wrong"
                      >
                        <Brain className="w-5 h-5 mr-2" />
                        練習錯題 ({wrongCount})
                      </Button>
                    </Link>
                  )}

                  <Link href="/import">
                    <Button
                      variant="outline"
                      size="lg"
                      className="w-full"
                      data-testid="button-import-more"
                    >
                      <Upload className="w-5 h-5 mr-2" />
                      匯入更多卡片
                    </Button>
                  </Link>

                  <AlertDialog>
                    <AlertDialogTrigger asChild>
                      <Button
                        variant="outline"
                        size="lg"
                        className="w-full text-destructive hover:text-destructive"
                        data-testid="button-delete-all"
                      >
                        <Trash2 className="w-5 h-5 mr-2" />
                        清除所有卡片
                      </Button>
                    </AlertDialogTrigger>
                    <AlertDialogContent>
                      <AlertDialogHeader>
                        <AlertDialogTitle>確定要清除所有卡片嗎？</AlertDialogTitle>
                        <AlertDialogDescription>
                          此操作將刪除所有 {cardCount} 張卡片和相關的答錯記錄，且無法復原。
                        </AlertDialogDescription>
                      </AlertDialogHeader>
                      <AlertDialogFooter>
                        <AlertDialogCancel>取消</AlertDialogCancel>
                        <AlertDialogAction
                          onClick={() => deleteAllMutation.mutate()}
                          data-testid="button-confirm-delete"
                        >
                          確定刪除
                        </AlertDialogAction>
                      </AlertDialogFooter>
                    </AlertDialogContent>
                  </AlertDialog>
                </div>
              </CardContent>
            </Card>
            </>
          ) : (
            <Card className="max-w-md mx-auto">
              <CardContent className="p-8 space-y-6 text-center">
                <div className="space-y-2">
                  <Upload className="w-16 h-16 mx-auto text-muted-foreground opacity-50" />
                  <p className="text-muted-foreground">
                    尚未匯入任何卡片
                  </p>
                </div>

                <Link href="/import">
                  <Button size="lg" className="w-full" data-testid="button-import-first">
                    <Upload className="w-5 h-5 mr-2" />
                    匯入第一組卡片
                  </Button>
                </Link>
              </CardContent>
            </Card>
          )}
        </div>
      </div>
    </div>
  );
}
