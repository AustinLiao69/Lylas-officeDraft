import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { BookOpen, Brain, TrendingUp, Users } from "lucide-react";

export default function Landing() {
  return (
    <div className="min-h-screen bg-gradient-to-b from-background to-muted">
      <div className="container mx-auto px-4 py-16">
        {/* Hero Section */}
        <div className="text-center mb-16">
          <h1 className="text-6xl font-bold mb-4" data-testid="text-app-name">
            Maliyaw
          </h1>
          <p className="text-2xl text-muted-foreground mb-8" data-testid="text-app-tagline">
            一天一點 自我改變
          </p>
          <p className="text-lg text-muted-foreground mb-8 max-w-2xl mx-auto">
            透過智慧型單字卡學習系統，每天進步一點點，累積成長的力量
          </p>
          <Button 
            size="lg" 
            onClick={() => window.location.href = "/api/login"}
            data-testid="button-login"
            className="text-lg px-8 py-6"
          >
            開始學習之旅
          </Button>
        </div>

        {/* Features Section */}
        <div className="grid md:grid-cols-2 lg:grid-cols-4 gap-6 mb-16">
          <Card className="hover-elevate">
            <CardHeader>
              <BookOpen className="w-12 h-12 mb-4 text-primary" />
              <CardTitle>智慧型單字卡</CardTitle>
            </CardHeader>
            <CardContent>
              <CardDescription>
                支援Excel批次匯入，快速建立您的學習卡片庫
              </CardDescription>
            </CardContent>
          </Card>

          <Card className="hover-elevate">
            <CardHeader>
              <Brain className="w-12 h-12 mb-4 text-primary" />
              <CardTitle>錯題追蹤</CardTitle>
            </CardHeader>
            <CardContent>
              <CardDescription>
                自動記錄答錯題目，針對性複習，提升學習效率
              </CardDescription>
            </CardContent>
          </Card>

          <Card className="hover-elevate">
            <CardHeader>
              <TrendingUp className="w-12 h-12 mb-4 text-primary" />
              <CardTitle>學習統計</CardTitle>
            </CardHeader>
            <CardContent>
              <CardDescription>
                即時追蹤學習進度和正確率，掌握學習成效
              </CardDescription>
            </CardContent>
          </Card>

          <Card className="hover-elevate">
            <CardHeader>
              <Users className="w-12 h-12 mb-4 text-primary" />
              <CardTitle>個人化學習</CardTitle>
            </CardHeader>
            <CardContent>
              <CardDescription>
                每位使用者擁有專屬的學習空間和進度記錄
              </CardDescription>
            </CardContent>
          </Card>
        </div>

        {/* How it works */}
        <div className="text-center mb-16">
          <h2 className="text-3xl font-bold mb-8">如何開始</h2>
          <div className="grid md:grid-cols-3 gap-8 max-w-4xl mx-auto">
            <div className="space-y-4">
              <div className="w-16 h-16 bg-primary/10 rounded-full flex items-center justify-center mx-auto">
                <span className="text-2xl font-bold text-primary">1</span>
              </div>
              <h3 className="text-xl font-semibold">註冊登入</h3>
              <p className="text-muted-foreground">
                使用Email或第三方帳號快速註冊
              </p>
            </div>

            <div className="space-y-4">
              <div className="w-16 h-16 bg-primary/10 rounded-full flex items-center justify-center mx-auto">
                <span className="text-2xl font-bold text-primary">2</span>
              </div>
              <h3 className="text-xl font-semibold">匯入卡片</h3>
              <p className="text-muted-foreground">
                上傳Excel或手動新增學習卡片
              </p>
            </div>

            <div className="space-y-4">
              <div className="w-16 h-16 bg-primary/10 rounded-full flex items-center justify-center mx-auto">
                <span className="text-2xl font-bold text-primary">3</span>
              </div>
              <h3 className="text-xl font-semibold">開始學習</h3>
              <p className="text-muted-foreground">
                隨機抽卡、翻面答題、追蹤進度
              </p>
            </div>
          </div>
        </div>

        {/* CTA */}
        <div className="text-center">
          <Card className="max-w-2xl mx-auto bg-primary/5 border-primary/20">
            <CardHeader>
              <CardTitle className="text-2xl">準備好開始了嗎？</CardTitle>
              <CardDescription className="text-lg">
                立即註冊，開啟您的學習之旅
              </CardDescription>
            </CardHeader>
            <CardContent>
              <Button 
                size="lg"
                onClick={() => window.location.href = "/api/login"}
                data-testid="button-login-cta"
              >
                立即開始
              </Button>
            </CardContent>
          </Card>
        </div>
      </div>
    </div>
  );
}
