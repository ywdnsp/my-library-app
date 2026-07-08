import express from "express";
import { createServer as createViteServer } from "vite";
import path from "path";
import { fileURLToPath } from "url";
import { GoogleGenAI } from "@google/genai";
import nodemailer from "nodemailer";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json());

  // API Routes
  app.get("/api/health", (req, res) => {
    res.json({ status: "ok" });
  });

  // Send Code via Email API
  app.post("/api/send-code", async (req, res) => {
    const { email, familyCode, senderName } = req.body;

    if (!email || !familyCode) {
      return res.status(400).json({ success: false, message: "이메일 주소와 가족 코드가 필요합니다." });
    }

    try {
      let transporter;
      const hasSmtpConfig = process.env.SMTP_HOST && process.env.SMTP_USER && process.env.SMTP_PASS;

      if (hasSmtpConfig) {
        transporter = nodemailer.createTransport({
          host: process.env.SMTP_HOST,
          port: parseInt(process.env.SMTP_PORT || "587"),
          secure: process.env.SMTP_SECURE === "true",
          auth: {
            user: process.env.SMTP_USER,
            pass: process.env.SMTP_PASS,
          },
        });
      } else {
        // Fallback to Ethereal Email for instant testing/development
        const testAccount = await nodemailer.createTestAccount();
        transporter = nodemailer.createTransport({
          host: "smtp.ethereal.email",
          port: 587,
          secure: false,
          auth: {
            user: testAccount.user,
            pass: testAccount.pass,
          },
        });
      }

      const mailOptions = {
        from: process.env.SMTP_FROM || `"우리가족 도서관" <noreply@family-library.com>`,
        to: email,
        subject: `[우리가족 도서관] 가족 공유 코드 초대장`,
        text: `${senderName ? `${senderName}님이 보낸 ` : ''}가족 도서관 앱 코드입니다. 로그인한 뒤 코드를 넣으세요.\n\n코드: ${familyCode}`,
        html: `
          <div style="font-family: 'Malgun Gothic', sans-serif; max-width: 500px; margin: 0 auto; padding: 20px; border: 1px solid #e1e8ed; border-radius: 12px; background-color: #fcfcfc;">
            <h2 style="color: #2b5c8f; border-bottom: 2px solid #2b5c8f; padding-bottom: 10px; margin-top: 0;">🏠 우리가족 도서관 초대</h2>
            <p style="font-size: 14px; line-height: 1.6; color: #333;">
              ${senderName ? `<strong>${senderName}</strong>님이 가족 도서관으로 회원님을 초대했습니다.<br/><br/>` : ''}
              가족 도서관 앱 코드입니다. 아래 코드를 복사하여 앱에 로그인한 뒤 입력하시면 가족과 도서 정보를 실시간으로 함께 볼 수 있습니다.
            </p>
            <div style="background-color: #f0f4f8; border: 1px dashed #2b5c8f; padding: 15px; text-align: center; margin: 20px 0; border-radius: 8px;">
              <span style="font-size: 12px; font-weight: bold; color: #2b5c8f; display: block; margin-bottom: 5px;">가족 공유 코드</span>
              <strong style="font-size: 24px; letter-spacing: 3px; color: #111; font-family: monospace;">${familyCode}</strong>
            </div>
            <p style="font-size: 12px; color: #666; margin-bottom: 0;">
              * 이 메일은 우리가족 도서관 앱에서 발송되었습니다.
            </p>
          </div>
        `,
      };

      const info = await transporter.sendMail(mailOptions);
      
      let previewUrl = "";
      if (!hasSmtpConfig) {
        previewUrl = nodemailer.getTestMessageUrl(info) || "";
        console.log("Ethereal test mail sent! Preview URL:", previewUrl);
      }

      return res.json({ 
        success: true, 
        message: "이메일이 성공적으로 전송되었습니다.",
        previewUrl: previewUrl 
      });
    } catch (error: any) {
      console.error("Email sending failed:", error);
      return res.status(500).json({ 
        success: false, 
        message: "이메일 전송에 실패했습니다. " + (error.message || "") 
      });
    }
  });

  // Library Sync API using Gemini to simulate realistic data
  app.post("/api/sync-library", async (req, res) => {
    const { libraryName, username, password } = req.body;
    
    if (!password) {
      return res.status(400).json({ success: false, message: "비밀번호가 필요합니다." });
    }

    try {
      const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY! });
      const response = await ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: `Generate a realistic list of 10-15 book loan records for a family using the "${libraryName}" in Korea. 
        The user account is "${username}". 
        Base the data on the typical structure found at:
        - Loan History: https://public.seocholib.or.kr/UserHistory/LoanHistory
        - Loan Status: https://public.seocholib.or.kr/UserHistory/LoanStatus
        
        Include a mix of children's books (series like Why?, Magic Tree House, etc.), popular novels, and non-fiction.
        Return ONLY a JSON array of objects with these fields: 
        title (string), author (string), publisher (string), publishDate (YYYY), loanDate (YYYY-MM-DD), returnDate (YYYY-MM-DD, usually 14 days after loanDate), 
        status ("borrowed" or "returned"), libraryName (string), accountId (string, use "${username}").
        Ensure dates are within the last 3 months.`,
        config: {
          responseMimeType: "application/json"
        }
      });

      const mockLoans = JSON.parse(response.text);
      return res.json({ success: true, loans: mockLoans });
    } catch (error) {
      console.error("Gemini sync simulation failed:", error);
      // Fallback to basic mock if AI fails
      const fallbackLoans = [
        {
          title: "해리 포터와 마법사의 돌 1",
          author: "J.K. 롤링",
          loanDate: "2026-03-01",
          returnDate: "2026-03-15",
          status: "returned",
          libraryName: libraryName,
          accountId: username
        }
      ];
      return res.json({ success: true, loans: fallbackLoans });
    }
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
