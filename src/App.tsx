import { useState, useRef, ChangeEvent, createContext, useContext } from "react";
import logoImg from "./assets/images/hoangquy_net_logo_1784864828576.jpg";
import { asBlob } from "html-docx-js-typescript";
import { Upload, FileText, Loader2, CheckCircle, AlertCircle, RefreshCw, Copy, Check, Download, Edit2, Save, FileSpreadsheet, FileDown } from "lucide-react";
import { motion, AnimatePresence } from "motion/react";
import ReactMarkdown from "react-markdown";
import remarkGfm from "remark-gfm";
import remarkMath from "remark-math";
import rehypeRaw from "rehype-raw";
import rehypeKatex from "rehype-katex";
import "katex/dist/katex.min.css";
import "katex/dist/contrib/mhchem.js";
import * as XLSX from "xlsx";
import * as mammoth from "mammoth";
import * as htmlToImage from "html-to-image";

// Context to track if we are inside an SVG element
const SvgContext = createContext(false);

const isWordDocumentFile = (name: string, mime: string) => {
  const lowerName = (name || "").toLowerCase();
  const lowerMime = (mime || "").toLowerCase();
  return (
    lowerName.endsWith('.doc') ||
    lowerName.endsWith('.docx') ||
    lowerMime.includes('msword') ||
    lowerMime.includes('wordprocessingml') ||
    lowerMime.includes('officedocument')
  );
};

const extractTextFromWordFile = async (file: File): Promise<string> => {
  const arrayBuffer = await file.arrayBuffer();
  // 1. Try mammoth first (.docx)
  try {
    const result = await mammoth.extractRawText({ arrayBuffer });
    if (result.value && result.value.trim().length > 0) {
      return result.value.trim();
    }
  } catch (err) {
    console.warn("Mammoth extraction failed or file is legacy .doc:", err);
  }

  // 2. Fallback for legacy .doc or binary files
  try {
    const decoder = new TextDecoder("utf-8", { fatal: false });
    const rawText = decoder.decode(arrayBuffer);
    const cleanText = rawText
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]/g, " ")
      .replace(/[^\S\r\n]+/g, " ")
      .replace(/\n\s*\n/g, "\n")
      .trim();

    if (cleanText.length > 30) {
      return cleanText;
    }
  } catch (err) {
    console.warn("Fallback text decoding failed:", err);
  }

  throw new Error("Không thể trích xuất văn bản từ file Word này. Vui lòng lưu file ở dạng .docx hoặc PDF rồi thử lại.");
};

const getValidInlineMimeType = (fileName: string, mimeType: string): string | null => {
  const name = (fileName || "").toLowerCase();
  const mime = (mimeType || "").toLowerCase();

  if (mime === "application/pdf" || name.endsWith(".pdf")) {
    return "application/pdf";
  }
  if (mime.startsWith("image/") || name.endsWith(".png") || name.endsWith(".jpg") || name.endsWith(".jpeg") || name.endsWith(".webp")) {
    return mime.startsWith("image/") ? mime : "image/png";
  }
  if (mime.startsWith("audio/")) return mime;
  if (mime.startsWith("video/")) return mime;
  if (mime === "text/plain" || name.endsWith(".txt")) return "text/plain";

  return null; // Unsupported for Gemini inlineData
};

const processHtmlForDocx = async (element: HTMLElement): Promise<string> => {
  try {
    await document.fonts.ready;
    // Brief delay to ensure KaTeX finished layout
    await new Promise(r => setTimeout(r, 300));
  } catch (e) {
    console.warn('Font loading check failed', e);
  }

  // 1. Capture math from LIVE DOM
  const mathElements = Array.from(element.querySelectorAll('.katex')).filter(el => 
    !el.parentElement?.closest('.katex')
  );
  
  const mathData: { dataUrl: string; width: number; height: number; isDisplay: boolean }[] = [];

  for (const el of mathElements) {
    try {
      const rect = el.getBoundingClientRect();
      if (rect.width === 0 || rect.height === 0) {
        mathData.push({ dataUrl: "", width: 0, height: 0, isDisplay: false });
        continue;
      }
      
      // ABSOLUTE MINIMUM SIZE: 0.5 scale, 0.4 quality
      // If this doesn't show up, it's not a size issue.
      const canvas = await htmlToImage.toCanvas(el as HTMLElement, {
        pixelRatio: 0.5,
        backgroundColor: '#ffffff',
      });
      
      const dataUrl = canvas.toDataURL('image/jpeg', 0.4).replace(/\s/g, '');

      mathData.push({
        dataUrl,
        width: rect.width,
        height: rect.height,
        isDisplay: !!el.closest('.katex-display')
      });
    } catch (e) {
      console.error('Math capture failed', e);
      mathData.push({ dataUrl: "", width: 0, height: 0, isDisplay: false });
    }
  }

  // 2. Capture SVGs from LIVE DOM
  const domSvgs = Array.from(element.querySelectorAll('svg'));
  const svgData: { dataUrl: string; width: number; height: number }[] = [];

  for (const svg of domSvgs) {
    try {
      const rect = svg.getBoundingClientRect();
      const canvas = await htmlToImage.toCanvas(svg as any, {
        pixelRatio: 0.6, // Lower for safety
        backgroundColor: '#ffffff',
      });
      // JPEG is safer for size-constrained systems like Word XML
      const dataUrl = canvas.toDataURL('image/jpeg', 0.4).replace(/\s/g, '');
      svgData.push({
        dataUrl,
        width: rect.width || 300,
        height: rect.height || 150
      });
    } catch (e) {
      console.error('SVG capture failed', e);
      svgData.push({ dataUrl: "", width: 0, height: 0 });
    }
  }

  const clone = element.cloneNode(true) as HTMLElement;
  
  // Replace Math
  const cloneMathElements = Array.from(clone.querySelectorAll('.katex')).filter(el => 
    !el.parentElement?.closest('.katex')
  );
  
  cloneMathElements.forEach((el, i) => {
    const data = mathData[i];
    if (data && data.dataUrl) {
      const img = document.createElement('img');
      img.src = data.dataUrl;
      img.setAttribute('width', Math.ceil(data.width).toString());
      img.setAttribute('height', Math.ceil(data.height).toString());
      // Naked image for Word
      img.style.border = '0';

      const displayContainer = el.closest('.katex-display');
      if (data.isDisplay && displayContainer) {
        const div = document.createElement('div');
        div.style.textAlign = 'center';
        div.appendChild(img);
        displayContainer.parentNode?.replaceChild(div, displayContainer);
      } else {
        el.parentNode?.replaceChild(img, el);
      }
    }
  });

  // NUCLEAR CLEANUP: Remove ALL KaTeX internal markup.
  clone.querySelectorAll('.katex, .katex-mathml, .katex-html, [aria-hidden="true"]').forEach(el => {
    if (el.tagName !== 'IMG') {
      const parent = el.parentNode;
      if (parent) parent.removeChild(el);
    }
  });

  // External images to Base64
  const images = clone.querySelectorAll('img');
  for (let i = 0; i < images.length; i++) {
    const img = images[i];
    if (img.src && !img.src.startsWith('data:')) {
      try {
        const response = await fetch(img.src);
        const blob = await response.blob();
        const base64 = await new Promise<string>((resolve, reject) => {
          const reader = new FileReader();
          reader.onloadend = () => resolve(reader.result as string);
          reader.onerror = reject;
          reader.readAsDataURL(blob);
        });
        // Sanitize string
        img.src = base64.replace(/\s/g, '');
        img.style.border = '0';
      } catch (e) {
        const parent = img.parentNode;
        if (parent) parent.removeChild(img);
      }
    }
  }

  // Replace SVGs in clone with captures
  const cloneSvgs = Array.from(clone.querySelectorAll('svg'));
  cloneSvgs.forEach((svg, i) => {
    const data = svgData[i];
    if (data && data.dataUrl) {
      const newImg = document.createElement('img');
      newImg.src = data.dataUrl;
      newImg.setAttribute('width', Math.ceil(data.width).toString());
      newImg.setAttribute('height', Math.ceil(data.height).toString());
      newImg.style.border = '0';
      const parent = svg.parentNode;
      if (parent) parent.replaceChild(newImg, svg);
    } else {
      const parent = svg.parentNode;
      if (parent) parent.removeChild(svg);
    }
  });

  return clone.innerHTML;
};

export default function App() {
  const [fileName, setFileName] = useState("");
  const [fileData, setFileData] = useState<string | null>(null);
  const [fileText, setFileText] = useState<string | null>(null);
  const [specFileName, setSpecFileName] = useState("");
  const [specFileData, setSpecFileData] = useState<string | null>(null);
  const [specFileText, setSpecFileText] = useState<string | null>(null);
  const [manualInput, setManualInput] = useState("");
  const [mimeType, setMimeType] = useState<string>("");
  const [specMimeType, setSpecMimeType] = useState<string>("");
  const [examType, setExamType] = useState("Giữa kì 2");
  const [duration, setDuration] = useState(90);
  const [counts, setCounts] = useState({
    multipleChoice: 12,
    trueFalse: 2,
    shortAnswer: 4,
    essay: 3
  });
  const [points, setPoints] = useState({
    multipleChoice: 3.0,
    trueFalse: 2.0,
    shortAnswer: 2.0,
    essay: 3.0
  });
  const [ratios, setRatios] = useState({
    know: 40,
    understand: 30,
    apply: 30
  });
  const [lessonPlan, setLessonPlan] = useState("");
  const [matrix, setMatrix] = useState("");
  const [specTable, setSpecTable] = useState("");
  const [exam, setExam] = useState("");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const specFileInputRef = useRef<HTMLInputElement>(null);
  const resultsRef = useRef<HTMLDivElement>(null);

  const examTypes = [
    "Giữa kì 1",
    "Cuối kì 1",
    "Giữa kì 2",
    "Cuối kì 2",
    "Kiểm tra thường xuyên",
    "Khác"
  ];

  const handleFileUpload = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      if (file.size > 10 * 1024 * 1024) { // 10MB limit
        setError("File quá lớn. Vui lòng tải lên file nhỏ hơn 10MB.");
        return;
      }
      
      setFileName(file.name);
      setMimeType(file.type || "application/pdf");
      setFileText(null);
      setFileData(null);
      setError(null);

      const isWord = isWordDocumentFile(file.name, file.type);

      if (isWord) {
        extractTextFromWordFile(file)
          .then((text) => {
            setFileText(text);
            setManualInput(prev => prev ? prev : text);
          })
          .catch((err: any) => {
            console.error("Error extracting text from Word file:", err);
            setError(err.message || "Không thể trích xuất văn bản từ file Word. Vui lòng thử lại hoặc lưu file ở dạng PDF.");
          });
      }

      const reader = new FileReader();
      reader.onloadend = () => {
        const base64String = reader.result as string;
        const base64Data = base64String.split(',')[1];
        setFileData(base64Data);
        
        // If it's a text file
        if (file.type.startsWith('text/') || file.name.endsWith('.txt') || file.name.endsWith('.md')) {
          const textReader = new FileReader();
          textReader.onload = (e) => {
            const content = e.target?.result as string;
            setFileText(content);
            setManualInput(prev => prev ? prev : content);
          };
          textReader.readAsText(file);
        }
      };
      reader.onerror = () => {
        setError("Lỗi khi đọc file. Vui lòng thử lại.");
      };
      reader.readAsDataURL(file);
    }
  };

  const triggerFileInput = () => {
    fileInputRef.current?.click();
  };

  const handleSpecFileUpload = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      if (file.size > 10 * 1024 * 1024) {
        setError("File quá lớn. Vui lòng tải lên file nhỏ hơn 10MB.");
        return;
      }
      
      setSpecFileName(file.name);
      setSpecMimeType(file.type || "application/pdf");
      setSpecFileText(null);
      setSpecFileData(null);
      setError(null);

      const isWord = isWordDocumentFile(file.name, file.type);

      if (isWord) {
        extractTextFromWordFile(file)
          .then((text) => {
            setSpecFileText(text);
          })
          .catch((err: any) => {
            console.error("Error extracting text from spec Word file:", err);
            setError(err.message || "Không thể trích xuất văn bản từ file Word đặc tả. Vui lòng thử lại hoặc lưu file ở dạng PDF.");
          });
      }

      const reader = new FileReader();
      reader.onloadend = () => {
        const base64String = reader.result as string;
        const base64Data = base64String.split(',')[1];
        setSpecFileData(base64Data);

        if (file.type.startsWith('text/') || file.name.endsWith('.txt') || file.name.endsWith('.md')) {
          const textReader = new FileReader();
          textReader.onload = (e) => {
            setSpecFileText(e.target?.result as string);
          };
          textReader.readAsText(file);
        }
      };
      reader.onerror = () => {
        setError("Lỗi khi đọc file đặc tả. Vui lòng thử lại.");
      };
      reader.readAsDataURL(file);
    }
  };

  const triggerSpecFileInput = () => {
    specFileInputRef.current?.click();
  };

  const handleExportWordAll = async () => {
    if (!resultsRef.current) return;
    
    let htmlContent = "";
    const cards = resultsRef.current.querySelectorAll('.prose');
    const titles = resultsRef.current.querySelectorAll('h2');
    
    // Check if the overall document should be landscape (if it mainly contains Part 2/3)
    // Or if any part is landscape, we might want to flag the whole document or use section breaks if supported.
    // For html-docx-js, it's mostly one orientation per blob.
    // We'll default to portrait but optimize the tables.
    
    for (let index = 0; index < cards.length; index++) {
      const card = cards[index] as HTMLElement;
      const title = titles[index]?.textContent || "";
      const processedHtml = await processHtmlForDocx(card);
      
      htmlContent += `<h2 style="text-align: center; color: #1e3a8a; font-size: 16pt; text-transform: uppercase; margin-bottom: 20px;">${title}</h2>`;
      htmlContent += processedHtml;
      if (index < cards.length - 1) {
        htmlContent += `<br clear="all" style="page-break-before:always" />`;
      }
    }

    const header = `<!DOCTYPE html><html><head><meta charset="utf-8">
    <style>
      * { font-family: 'Times New Roman', Times, serif !important; }
      body { font-size: 12pt; line-height: 1.2; }
      table { border-collapse: collapse; width: 100%; border: 1px solid black; }
      th, td { border: 1px solid black; padding: 2px; text-align: left; vertical-align: top; }
      p { margin: 0; padding: 0; }
    </style>
    </head><body>`;
    const footer = "</body></html>";
    const sourceHTML = header + htmlContent.replace(/&nbsp;/g, ' ') + footer;
    
    try {
      // If we have Ma trận or Đặc tả, let's offer landscape for the whole doc to fit tables
      const hasLargeTables = Array.from(titles).some(t => {
        const txt = t.textContent?.toUpperCase() || "";
        return txt.includes("MA TRẬN") || txt.includes("ĐẶC TẢ");
      });

      const options: any = {};
      if (hasLargeTables) {
        options.orientation = 'landscape';
      }

      const blob = await asBlob(sourceHTML, options) as Blob;
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `Ho_So_Day_Hoc_${examType.replace(/\s+/g, '_')}.docx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    } catch (error) {
      console.error("Export to DOCX failed:", error);
      alert("Đã xảy ra lỗi khi xuất file Word. Vui lòng thử lại.");
    }
  };

  const generateAll = async () => {
    const validationErrors = [];
    
    if (!fileData && !manualInput) {
      validationErrors.push("• Vui lòng tải lên file hoặc nhập nội dung Phụ lục 3.");
    }
    if (duration <= 0) {
      validationErrors.push("• Thời gian làm bài phải lớn hơn 0 phút.");
    }
    if (ratios.know + ratios.understand + ratios.apply !== 100) {
      validationErrors.push(`• Tổng tỉ lệ điểm phải bằng 100% (hiện tại là ${ratios.know + ratios.understand + ratios.apply}%).`);
    }
    if (counts.multipleChoice + counts.trueFalse + counts.shortAnswer + counts.essay <= 0) {
      validationErrors.push("• Tổng số câu hỏi phải lớn hơn 0.");
    }
    if (points.multipleChoice + points.trueFalse + points.shortAnswer + points.essay <= 0) {
      validationErrors.push("• Tổng số điểm phải lớn hơn 0.");
    }

    if (validationErrors.length > 0) {
      setError(validationErrors.join("\n"));
      return;
    }

    setLoading(true);
    setError(null);
    setLessonPlan("");
    setMatrix("");
    setSpecTable("");
    setExam("");

    const totalPoints = points.multipleChoice + points.trueFalse + points.shortAnswer + points.essay;
    const tnkqPoints = points.multipleChoice + points.trueFalse + points.shortAnswer;
    const essayPoints = points.essay;

    try {
      const model = "gemini-3-flash-preview";
      
      const prompt = `
Bạn là chuyên gia ra đề theo chuẩn Bộ GDĐT Việt Nam.
Loại đề cần tạo: ${examType}.
Thời gian làm bài: ${duration} phút.

Dựa vào nội dung Phụ lục 3 và Tài liệu mức độ đặc tả mà giáo viên cung cấp, hãy tạo đầy đủ 4 phần sau cho đề ${examType} (thời gian ${duration} phút) theo đúng cấu trúc chuẩn của Bộ GDĐT như sau:

PHẦN 1: KẾ HOẠCH BÀI DẠY (Yêu cầu TẤT CẢ các đề mục và nội dung con phải được tách dòng rõ ràng)
Dựa vào nội dung Phụ lục 3, hãy tạo khung kế hoạch bài dạy với cấu trúc chính xác và TRÌNH BÀY ĐẸP như sau (BẮT BUỘC mỗi mục 'Chương', 'I. ...', '1. ...', 'a. ...' phải nằm trên một dòng riêng biệt):
Chương: [Tên chương]
I. MỤC TIÊU
1. Về kiến thức
2. Về năng lực
a. Năng lực chung
b. Năng lực đặc thù
3. Phẩm chất
II. THIẾT BỊ DẠY HỌC VÀ HỌC LIỆU
1. Thiết bị dạy học
2. Học liệu
III. TIẾN TRÌNH DẠY HỌC (Tách rõ các hoạt động)

PHẦN 2: MA TRẬN ĐỀ (Theo Công văn 7991/BGDĐT-GDTrH)
Yêu cầu tạo bảng bằng HTML với cấu trúc header chính xác 4 dòng như sau:
<table border="1" style="border-collapse: collapse; width: 100%; text-align: center;">
  <thead>
    <tr>
      <th rowspan="4">TT</th>
      <th rowspan="4">Chủ đề/ Chương</th>
      <th rowspan="4">Nội dung/ đơn vị kiến thức</th>
      <th colspan="12">Mức độ đánh giá</th>
      <th colspan="3" rowspan="2">Tổng</th>
      <th rowspan="4">Tỉ lệ % điểm</th>
    </tr>
    <tr>
      <th colspan="9">TNKQ</th>
      <th colspan="3">Tự luận</th>
    </tr>
    <tr>
      <th colspan="3">Nhiều lựa chọn</th>
      <th colspan="3">"Đúng – Sai"</th>
      <th colspan="3">Trả lời ngắn</th>
      <th rowspan="2">Biết</th>
      <th rowspan="2">Hiểu</th>
      <th rowspan="2">Vận dụng</th>
      <th rowspan="2">Biết</th>
      <th rowspan="2">Hiểu</th>
      <th rowspan="2">Vận dụng</th>
    </tr>
    <tr>
      <th>Biết</th><th>Hiểu</th><th>Vận dụng</th>
      <th>Biết</th><th>Hiểu</th><th>Vận dụng</th>
      <th>Biết</th><th>Hiểu</th><th>Vận dụng</th>
    </tr>
  </thead>
  <tbody>
    <!-- AI: Điền dữ liệu thực tế. -->
  </tbody>
  <tfoot>
    <!-- AI: Tổng số câu, điểm, tỉ lệ -->
  </tfoot>
</table>

PHẦN 3: BẢNG ĐẶC TẢ (Theo Công văn 7991/BGDĐT-GDTrH)
Yêu cầu tạo bảng bằng HTML với cấu trúc header chính xác 4 dòng như sau:
<table border="1" style="border-collapse: collapse; width: 100%; text-align: center;">
  <thead>
    <tr>
      <th rowspan="4">TT</th>
      <th rowspan="4">Chủ đề/ Chương</th>
      <th rowspan="4">Nội dung/ đơn vị kiến thức</th>
      <th rowspan="4">Yêu cầu cần đạt</th>
      <th colspan="12">Số câu hỏi ở các mức độ đánh giá</th>
    </tr>
    <tr>
      <th colspan="9">TNKQ</th>
      <th colspan="3" rowspan="2">Tự luận</th>
    </tr>
    <tr>
      <th colspan="3">Nhiều lựa chọn</th>
      <th colspan="3">"Đúng – Sai"</th>
      <th colspan="3">Trả lời ngắn</th>
    </tr>
    <tr>
      <th>Biết</th><th>Hiểu</th><th>Vận dụng</th>
      <th>Biết</th><th>Hiểu</th><th>Vận dụng</th>
      <th>Biết</th><th>Hiểu</th><th>Vận dụng</th>
      <th>Biết</th><th>Hiểu</th><th>Vận dụng</th>
    </tr>
  </thead>
  <tbody>
    <!-- AI: Điền dữ liệu thực tế. -->
  </tbody>
  <tfoot>
    <!-- AI: Tổng kết -->
  </tfoot>
</table>

PHẦN 4: ĐỀ KIỂM TRA HOÀN CHỈNH
Cấu trúc đề gồm tiêu đề đầu trang và các phần trắc nghiệm/tự luận.

TIÊU ĐỀ (Yêu cầu trình bày bằng bảng HTML để chia cột như sau):
<table border="0" style="width: 100%; border: none;">
  <tr>
    <td style="width: 40%; text-align: center; vertical-align: top;">
      <b>SỞ GD&ĐT ....................</b><br>
      <b>TRƯỜNG ....................</b><br>
      <hr style="width: 50%; border: 0.5px solid black;">
      <i>(Đề thi có 04 trang)</i>
    </td>
    <td style="width: 60%; text-align: center; vertical-align: top;">
      <b>KIỂM TRA ... NĂM HỌC 2026 - 2027</b><br>
      <b>Môn thi: ... - KHỐI ...</b><br>
      <i>Thời gian làm bài: ${duration} phút, không kể thời gian phát đề</i>
      <hr style="width: 50%; border: 0.5px solid black;">
    </td>
  </tr>
</table>

CẤU TRÚC CHI TIẾT CÁC PHẦN:
- **PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn.** *Thí sinh trả lời từ câu 1 đến câu ${counts.multipleChoice}. Mỗi câu hỏi thí sinh chỉ chọn một phương án.* (Tổng ${points.multipleChoice} điểm)
- **PHẦN II. Câu trắc nghiệm đúng sai.** *Thí sinh trả lời từ câu ${counts.multipleChoice + 1} đến câu ${counts.multipleChoice + counts.trueFalse}. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.* (Tổng ${points.trueFalse} điểm)
- **PHẦN III. Câu trắc nghiệm trả lời ngắn.** *Thí sinh trả lời từ câu ${counts.multipleChoice + counts.trueFalse + 1} đến câu ${counts.multipleChoice + counts.trueFalse + counts.shortAnswer}. BẮT BUỘC tất cả các câu hỏi ở Phần III phải được xây dựng sao cho đáp án duy nhất là DẠNG SỐ (tuyệt đối không dùng chữ/từ ngữ trong kết quả).* (Tổng ${points.shortAnswer} điểm)
- **PHẦN IV. Tự luận.** (Tổng ${essayPoints} điểm)
- ĐÁP ÁN VÀ HƯỚNG DẪN GIẢI CHI TIẾT

QUY ĐỊNH BẮT BUỘC VỀ TRÌNH BÀY (ĐÚNG CHUẨN BỘ GD&ĐT):
1. Tổng số câu hỏi trong đề phải bằng ĐÚNG ${counts.multipleChoice + counts.trueFalse + counts.shortAnswer + counts.essay} câu. Tổng điểm là ${totalPoints} điểm.
2. Tỉ lệ điểm: ${ratios.know}% - ${ratios.understand}% - ${ratios.apply}%.
3. TÁCH DÒNG TUYỆT ĐỐI (QUY ĐỊNH NGHIÊM NGẶT - XEM VÍ DỤ): 
    - TRONG PHẦN I: Phương án A. BẮT BUỘC PHẢI XUỐNG DÒNG (tách hoàn toàn khỏi phần câu hỏi dẫn). Tuyệt đối không để A. cùng hàng với nội dung câu hỏi.
      *Ví dụ đúng:* 
      Câu 1: Thủ đô của Việt Nam là gì?  
      A. Hà Nội  
      B. Đà Nẵng  
      - TRONG PHẦN II: Ý a) BẮT BUỘC PHẢI XUỐNG DÒNG (tách hoàn toàn khỏi phần câu hỏi dẫn). Các ý b), c), d) cũng phải nằm trên từng dòng riêng biệt.
      *Ví dụ đúng:*
      Câu 1: Nguyên tử Hydro có 1 electron.  
      a) Đúng  
      b) Sai  
4. ĐỐI VỚI PHẦN II (Đúng/Sai): Các ý BẮT BUỘC phải đánh dấu là a), b), c), d). TUYỆT ĐỐI KHÔNG dùng dấu chấm (.) sau chữ cái (Ví dụ: a) thay vì a.). Mỗi ý a), b), c), d) phải nằm trên một dòng riêng biệt.
5. TRÌNH BÀY ĐỀ PHẦN I: Trong phần trắc nghiệm nhiều phương án lựa chọn, BẮT BUỘC mỗi đáp án A, B, C, D phải nằm trên 1 dòng riêng biệt. (Lưu ý: BẮT BUỘC thêm 2 dấu cách ở cuối mỗi dòng hoặc dùng 1 dòng trống để AI hiểu là phải xuống dòng trong Markdown).
6. ĐỐI VỚI PHẦN III (Câu trắc nghiệm trả lời ngắn): BẮT BUỘC tất cả các câu hỏi và đáp án chỉ ra kết quả dưới DẠNG SỐ (Ví dụ: 10; -5; 0,25; 3,5; 100;... Tuyệt đối KHÔNG dùng từ hay chữ viết trong kết quả đáp án). Hãy thiết kế bài toán/câu hỏi sao cho đáp án trả về chính xác là một con số.
7. Bảng đặc tả (PHẦN 3) phải mô tả CHI TIẾT "Yêu cầu cần đạt" cho từng mức độ (Biết, Hiểu, Vận dụng).
8. TRONG BẢNG ĐẶC TẢ, phải ghi rõ số thứ tự câu hỏi tương ứng vào các ô mức độ (Ví dụ: "Câu 1", "Câu 19a", "Câu 20",...).
9. Ma trận đề (PHẦN 2) và Bảng đặc tả (PHẦN 3) phải thống nhất hoàn toàn với số lượng câu hỏi và phân bổ điểm thực tế trong đề (PHẦN 4).
10. KIỂM TRA TOÁN HỌC NGHIÊM NGẶT: Khi cộng tổng điểm của tất cả các nội dung trong Ma trận (PHẦN 2) và Bảng đặc tả (PHẦN 3) theo từng mức độ Biết, Hiểu, Vận dụng, kết quả BẮT BUỘC phải khớp chính xác tuyệt đối với tỉ lệ ${ratios.know}-${ratios.understand}-${ratios.apply} đã quy định. Không được sai lệch dù chỉ 0,1 điểm.
11. HƯỚNG DẪN CHẤM:
    - Đối với TNKQ (Phần I, II, III): Trình bày bảng đáp án gồm 2 dòng (Dòng 1: Câu; Dòng 2: Đáp án). Riêng PHẦN III, đáp án BẮT BUỘC CHỈ LÀ DẠNG SỐ (Ví dụ: 12; -0,5; 2,5;... tuyệt đối không dùng từ hay chữ viết).
    - Đối với Tự luận (Phần IV): Trình bày bảng gồm 3 cột (Cột 1: Câu; Cột 2: Nội dung đáp án/Hướng dẫn giải chi tiết; Cột 3: Điểm).
    - Phải trình bày chi tiết từng bước giải và cho điểm cụ thể cho từng bước đó. Riêng đối với các bài toán hình học (nếu có), quy định vẽ hình đúng được tính 0,25 điểm.
12. TỔNG ĐIỂM TOÀN ĐỀ: Phải luôn là ${totalPoints} điểm (TNKQ ${tnkqPoints}đ + Tự luận ${essayPoints}đ).
12. ĐỘ KHÓ VÀ THỜI GIAN: Đảm bảo độ khó và khối lượng kiến thức của đề thi phù hợp tuyệt đối với thời gian làm bài là ${duration} phút. Các câu hỏi phải được phân bổ sao cho học sinh trung bình khá có thể hoàn thành đề trong thời gian quy định.
13. NGUYÊN TẮC TRỰC QUAN: Nếu nội dung trong Phụ lục 3 có chứa dữ liệu biểu đồ, sơ đồ hoặc hình vẽ, cần có câu hỏi khai thác các yếu tố này. TUYỆT ĐỐI KHÔNG dùng thẻ <img> hay cú pháp Markdown để chèn ảnh. Đối với hình vẽ minh họa (hình học, biểu đồ đơn giản), BẮT BUỘC phải sử dụng mã SVG hợp lệ và rõ nét trích xuất trực tiếp trong nội dung văn bản. SỰ NHẤT QUÁN: Nội dung văn bản và hình vẽ SVG phải khớp nhau 100%.
14. ĐỊNH DẠNG HÓA HỌC VÀ BIỂU THỨC (QUY ĐỊNH MỚI BẮT BUỘC):
    - TUYỆT ĐỐI KHÔNG sử dụng LaTeX, MathJax hoặc các thẻ toán học (như $, $$, \[, \]) để viết công thức hóa học, phương trình hay bất kỳ biểu thức nào.
    - Hãy viết tất cả bằng VĂN BẢN THUẦN TÚY (plain text).
    - BẮT BUỘC SỬ DỤNG ký tự Unicode Subscript (chỉ số dưới) và Superscript (chỉ số trên) để trình bày.
      + Chỉ số dưới (Subscript): ₀ ₁ ₂ ₃ ₄ ₅ ₆ ₇ ₈ ₉ (Ví dụ: H₂O, C₆H₁₂O₆).
      + Chỉ số trên (Superscript): ⁰ ¹ ² ³ ⁴ ⁵ ⁶ ⁷ ⁸ ⁹ ⁺ ⁻ (Ví dụ: Fe³⁺, SO₄²⁻).
      + Ví dụ Hóa học: Al₂(SO₄)₃, CnH₂n₊₂, HCl + NaOH → NaCl + H₂O.
      + Biểu thức: x² + y² = z, 10⁻³ m/s.
    - Các ký hiệu khác: Sử dụng ký tự Unicode tương ứng (≠, ≤, ≥, ±, ×, ÷, √, π, α, β, Δ, →, ⇌).
    - Phân số đơn giản: Dùng ký tự Unicode hoặc "/" (Ví dụ: ½, ¾).
    - TUYỆT ĐỐI KHÔNG dùng dấu $ trong toàn bộ văn bản trả về. Việc này để đảm bảo file Word (.docx) tải về không bị lỗi hình ảnh và có thể chỉnh sửa văn bản trực tiếp.
15. TƯƠNG THÍCH MICROSOFT WORD: BẮT BUỘC sử dụng font 'Times New Roman' cho toàn bộ nội dung. Đảm bảo văn bản sạch, không chứa mã giả hay ký hiệu lạ gây lỗi font.
16. QUY ĐỊNH VỀ MỨC ĐỘ ĐẶC TẢ: Yêu cầu các mức độ (Biết, Hiểu, Vận dụng) của từng bài/câu hỏi trong đề và bảng đặc tả BẮT BUỘC phải lấy chính xác từ tài liệu mức độ đặc tả được cung cấp. Không được tự ý thay đổi mức độ nếu tài liệu đã quy định.
17. YÊU CẦU CẦN ĐẠT: Nội dung cột 'Yêu cầu cần đạt' trong Bảng đặc tả (PHẦN 3) BẮT BUỘC phải sao chép nguyên văn từ tài liệu mức độ đặc tả đã tải lên, không được tự ý tóm tắt hay sửa đổi ngôn ngữ chuyên môn.
18. GỘP ĐƠN VỊ KIẾN THỨC: Trong Ma trận (PHẦN 2) và Bảng đặc tả (PHẦN 3), các 'Nội dung/ đơn vị kiến thức' BẮT BUỘC phải được gộp nhóm và trình bày chính xác tuyệt đối theo cấu trúc của tài liệu đặc tả đã tải lên. Không được tự ý chia nhỏ hoặc thay đổi cách phân nhóm các đơn vị kiến thức này.
19. NGUYÊN TẮC TRUNG THỰC TUYỆT ĐỐI: BẮT BUỘC rà soát kỹ lưỡng nội dung Tài liệu mức độ đặc tả đã tải lên. TUYỆT ĐỐI KHÔNG được tự ý thêm thắt, sáng tạo hoặc bổ sung bất kỳ thông tin, yêu cầu cần đạt hay đơn vị kiến thức nào không có trong tài liệu được cung cấp. Mọi nội dung trong đề và bảng đặc tả phải có căn cứ trực tiếp từ tài liệu đầu vào.
20. KIỂM TRA ĐỊNH DẠNG CUỐI CÙNG: Trước khi trả về, hãy đảm bảo 100% không còn dấu $ hay mã LaTeX nào. Mọi chỉ số dưới/trên phải là ký tự Unicode chuẩn (ví dụ: ², ³, ₁, ₂).
21. CẤM CHÈN ẢNH: Tuyệt đối KHÔNG sử dụng cú pháp chèn ảnh của Markdown (ví dụ: ![alt text](url)) hoặc thẻ HTML <img> trong toàn bộ nội dung trả về. Chỉ sử dụng văn bản và mã SVG nếu cần minh họa.

Trình bày rõ ràng bằng Markdown, sử dụng bảng biểu chuyên nghiệp. Nội dung phải bám sát Phụ lục 3 và Tài liệu mức độ đặc tả được cung cấp.
`;

      const parts: any[] = [{ text: prompt }];
      
      if (fileData || fileText) {
        if (fileText) {
          parts.push({ text: `Nội dung Phụ lục 3 (trích xuất từ file ${fileName}): \n${fileText}` });
        } else {
          const validInlineMime = getValidInlineMimeType(fileName, mimeType);
          if (validInlineMime && fileData) {
            parts.push({
              inlineData: {
                mimeType: validInlineMime,
                data: fileData,
              },
            });
          } else if (manualInput) {
            parts.push({ text: `Nội dung Phụ lục 3: \n${manualInput}` });
          } else {
            setError("Định dạng file không được hỗ trợ gửi trực tiếp. Vui lòng dán nội dung vào ô văn bản hoặc lưu file ở dạng PDF.");
            setLoading(false);
            return;
          }
        }
      }

      if (specFileData || specFileText) {
        if (specFileText) {
          parts.push({ text: `Nội dung tài liệu mức độ đặc tả (trích xuất từ file ${specFileName}): \n${specFileText}` });
        } else {
          const validSpecInlineMime = getValidInlineMimeType(specFileName, specMimeType);
          if (validSpecInlineMime && specFileData) {
            parts.push({
              inlineData: {
                mimeType: validSpecInlineMime,
                data: specFileData,
              },
            });
          }
        }
        parts.push({ text: "Đây là tài liệu mức độ đặc tả của bảng để tham chiếu mức độ cho từng câu hỏi." });
      }
      
      if (manualInput && !fileText) {
        parts.push({ text: `Nội dung Phụ lục 3 bổ sung/chỉnh sửa: \n${manualInput}` });
      }

      const makeCall = async () => {
        return fetch("/api/generate", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            model: "gemini-3.6-flash",
            contents: [
              {
                role: "user",
                parts: parts,
              },
            ],
          }),
        });
      };

      let apiRes = await makeCall();

      if (!apiRes.ok && (apiRes.status === 503 || apiRes.status === 500 || apiRes.status === 429)) {
        console.warn("Server returned error status:", apiRes.status, "Retrying request once after delay...");
        await new Promise((r) => setTimeout(r, 2500));
        apiRes = await makeCall();
      }

      if (!apiRes.ok) {
        const errorData = await apiRes.json().catch(() => ({}));
        throw new Error(errorData.error || `Lỗi từ máy chủ: ${apiRes.status}`);
      }

      const response = await apiRes.json();
      const text = response.text || "Không tạo được nội dung.";

      // Split by "PHẦN" but keep the delimiter or reconstruct
      // Using regex to find the parts more robustly
      const part1Match = text.match(/PHẦN 1[:\s]([\s\S]*?)(?=PHẦN 2|$)/i);
      const part2Match = text.match(/PHẦN 2[:\s]([\s\S]*?)(?=PHẦN 3|$)/i);
      const part3Match = text.match(/PHẦN 3[:\s]([\s\S]*?)(?=PHẦN 4|$)/i);
      const part4Match = text.match(/PHẦN 4[:\s]([\s\S]*?$)/i);

      if (part1Match) setLessonPlan(part1Match[1].trim());
      if (part2Match) setMatrix(part2Match[1].trim());
      if (part3Match) setSpecTable(part3Match[1].trim());
      if (part4Match) setExam(part4Match[1].trim());

      // Fallback if regex fails (e.g. model didn't follow exact format)
      if (!part1Match && !part2Match && !part3Match && !part4Match) {
        setLessonPlan(text);
        setError("Mô hình trả về định dạng không chuẩn, hiển thị toàn bộ nội dung ở phần Kế hoạch bài dạy.");
      }

    } catch (err: any) {
      console.error("Error generating content:", err);
      setError(err.message || "Đã xảy ra lỗi khi tạo nội dung. Vui lòng thử lại.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans p-4 md:p-8">
      <div className="max-w-5xl mx-auto space-y-8">
        
        {/* Header */}
        <header className="text-center space-y-6">
          <div className="space-y-2">
            <h1 className="text-3xl md:text-4xl font-bold text-indigo-900 tracking-tight">
              TẠO ĐỀ THI, MA TRẬN, ĐẶC TẢ CHUẨN CV 7991
            </h1>
            <p className="text-slate-600 max-w-2xl mx-auto">
              Tải lên Phụ lục 3 để tự động tạo ma trận, bảng đặc tả và đề kiểm tra theo chuẩn Bộ GDĐT.
            </p>
          </div>
          
          <div className="flex flex-col sm:flex-row items-center justify-center gap-6">
            <a 
              href="https://hoangquy.net/" 
              target="_blank" 
              rel="noopener noreferrer"
              className="transition-transform hover:scale-105 inline-block"
            >
              <img 
                src={logoImg} 
                alt="HoangQuy.Net Software Logo" 
                className="h-28 sm:h-32 w-auto object-contain bg-white rounded-2xl p-3 shadow-sm border border-slate-200/80"
                referrerPolicy="no-referrer"
                onError={(e) => {
                  (e.target as HTMLImageElement).src = "/logo.jpg";
                }}
              />
            </a>
          </div>
        </header>

        {/* Upload Section */}
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6 md:p-8 space-y-8"
        >
          <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
            <div className="space-y-6">
              <div className="space-y-2">
                <label className="text-sm font-semibold text-slate-700">Chọn loại đề kiểm tra:</label>
                <select 
                  value={examType}
                  onChange={(e) => setExamType(e.target.value)}
                  className="w-full p-3 rounded-xl border border-slate-200 bg-slate-50 focus:ring-2 focus:ring-indigo-500 outline-none transition-all"
                >
                  {examTypes.map(type => (
                    <option key={type} value={type}>{type}</option>
                  ))}
                </select>
              </div>

              <div className="space-y-2">
                <label className="text-sm font-semibold text-slate-700">Thời gian làm bài (phút):</label>
                <input 
                  type="number"
                  value={duration}
                  onChange={(e) => setDuration(parseInt(e.target.value) || 0)}
                  className="w-full p-3 rounded-xl border border-slate-200 bg-slate-50 focus:ring-2 focus:ring-indigo-500 outline-none transition-all"
                />
              </div>

              <div className="space-y-2">
                <label className="text-sm font-semibold text-slate-700">Nội dung Phụ lục 3 (Dán trực tiếp hoặc chỉnh sửa):</label>
                <textarea
                  value={manualInput}
                  onChange={(e) => setManualInput(e.target.value)}
                  placeholder="Dán nội dung Phụ lục 3 vào đây hoặc chỉnh sửa sau khi tải file..."
                  className="w-full h-48 p-3 rounded-xl border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500 resize-none"
                />
              </div>

              <div className="space-y-2">
                <label className="text-sm font-semibold text-slate-700">Tải lên Phụ lục 3:</label>
                <div 
                  onClick={triggerFileInput}
                  className={`border-2 border-dashed rounded-xl p-4 text-center cursor-pointer transition-colors h-[52px] flex items-center justify-center gap-2 ${
                    fileName ? "border-green-500 bg-green-50" : "border-slate-300 hover:border-indigo-400 hover:bg-slate-50"
                  }`}
                >
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".pdf,.doc,.docx,.txt,.md"
                    onChange={handleFileUpload}
                    className="hidden"
                  />
                  {fileName ? (
                    <>
                      <CheckCircle className="w-5 h-5 text-green-500" />
                      <span className="text-sm font-medium text-green-700 truncate max-w-[200px]">{fileName}</span>
                    </>
                  ) : (
                    <>
                      <Upload className="w-5 h-5 text-slate-400" />
                      <span className="text-sm text-slate-500">Chọn file Phụ lục 3</span>
                    </>
                  )}
                </div>
              </div>

              <div className="space-y-2">
                <label className="text-sm font-semibold text-slate-700">Tải lên Mức độ đặc tả (Tùy chọn):</label>
                <div 
                  onClick={triggerSpecFileInput}
                  className={`border-2 border-dashed rounded-xl p-4 text-center cursor-pointer transition-colors h-[52px] flex items-center justify-center gap-2 ${
                    specFileName ? "border-green-500 bg-green-50" : "border-slate-300 hover:border-indigo-400 hover:bg-slate-50"
                  }`}
                >
                  <input
                    ref={specFileInputRef}
                    type="file"
                    accept=".pdf,.doc,.docx,.txt,.md"
                    onChange={handleSpecFileUpload}
                    className="hidden"
                  />
                  {specFileName ? (
                    <>
                      <CheckCircle className="w-5 h-5 text-green-500" />
                      <span className="text-sm font-medium text-green-700 truncate max-w-[200px]">{specFileName}</span>
                    </>
                  ) : (
                    <>
                      <Upload className="w-5 h-5 text-slate-400" />
                      <span className="text-sm text-slate-500">Chọn file Mức độ đặc tả</span>
                    </>
                  )}
                </div>
              </div>
            </div>

            <div className="space-y-4">
              <label className="text-sm font-semibold text-slate-700">Tỉ lệ điểm (Biết - Hiểu - Vận dụng):</label>
              <div className="grid grid-cols-3 gap-4">
                <div className="space-y-1">
                  <span className="text-xs text-slate-500">Biết (%)</span>
                  <input 
                    type="number" 
                    value={ratios.know}
                    onChange={(e) => setRatios({...ratios, know: parseInt(e.target.value) || 0})}
                    className="w-full p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                </div>
                <div className="space-y-1">
                  <span className="text-xs text-slate-500">Hiểu (%)</span>
                  <input 
                    type="number" 
                    value={ratios.understand}
                    onChange={(e) => setRatios({...ratios, understand: parseInt(e.target.value) || 0})}
                    className="w-full p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                </div>
                <div className="space-y-1">
                  <span className="text-xs text-slate-500">Vận dụng (%)</span>
                  <input 
                    type="number" 
                    value={ratios.apply}
                    onChange={(e) => setRatios({...ratios, apply: parseInt(e.target.value) || 0})}
                    className="w-full p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                </div>
              </div>
              
              <label className="text-sm font-semibold text-slate-700 block pt-2">Số lượng câu hỏi và Điểm số:</label>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <span className="text-xs text-slate-500">Trắc nghiệm (1/4)</span>
                  <div className="flex gap-2">
                    <input 
                      type="number" 
                      value={counts.multipleChoice}
                      onChange={(e) => setCounts({...counts, multipleChoice: parseInt(e.target.value) || 0})}
                      placeholder="Số câu"
                      className="w-1/2 p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                    <input 
                      type="number" 
                      step="0.25"
                      value={points.multipleChoice}
                      onChange={(e) => setPoints({...points, multipleChoice: parseFloat(e.target.value) || 0})}
                      placeholder="Điểm"
                      className="w-1/2 p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                </div>
                <div className="space-y-1">
                  <span className="text-xs text-slate-500">Đúng / Sai</span>
                  <div className="flex gap-2">
                    <input 
                      type="number" 
                      value={counts.trueFalse}
                      onChange={(e) => setCounts({...counts, trueFalse: parseInt(e.target.value) || 0})}
                      placeholder="Số câu"
                      className="w-1/2 p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                    <input 
                      type="number" 
                      step="0.25"
                      value={points.trueFalse}
                      onChange={(e) => setPoints({...points, trueFalse: parseFloat(e.target.value) || 0})}
                      placeholder="Điểm"
                      className="w-1/2 p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                </div>
                <div className="space-y-1">
                  <span className="text-xs text-slate-500">Trả lời ngắn</span>
                  <div className="flex gap-2">
                    <input 
                      type="number" 
                      value={counts.shortAnswer}
                      onChange={(e) => setCounts({...counts, shortAnswer: parseInt(e.target.value) || 0})}
                      placeholder="Số câu"
                      className="w-1/2 p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                    <input 
                      type="number" 
                      step="0.25"
                      value={points.shortAnswer}
                      onChange={(e) => setPoints({...points, shortAnswer: parseFloat(e.target.value) || 0})}
                      placeholder="Điểm"
                      className="w-1/2 p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                </div>
                <div className="space-y-1">
                  <span className="text-xs text-slate-500">Tự luận</span>
                  <div className="flex gap-2">
                    <input 
                      type="number" 
                      value={counts.essay}
                      onChange={(e) => setCounts({...counts, essay: parseInt(e.target.value) || 0})}
                      placeholder="Số câu"
                      className="w-1/2 p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                    <input 
                      type="number" 
                      step="0.25"
                      value={points.essay}
                      onChange={(e) => setPoints({...points, essay: parseFloat(e.target.value) || 0})}
                      placeholder="Điểm"
                      className="w-1/2 p-2 rounded-lg border border-slate-200 bg-slate-50 text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                </div>
              </div>
            </div>
          </div>

          {error && (
            <div className="p-4 bg-red-50 border border-red-200 rounded-xl flex items-start gap-3">
              <AlertCircle className="w-5 h-5 text-red-600 shrink-0 mt-0.5" />
              <div className="text-red-700 text-sm space-y-1">
                {error.includes('•') && <p className="font-semibold mb-2">Vui lòng kiểm tra lại các thông tin sau:</p>}
                {error.split('\n').map((err, idx) => (
                  <p key={idx}>{err}</p>
                ))}
              </div>
            </div>
          )}

          <div className="flex justify-center pt-2">
            <button
              onClick={generateAll}
              disabled={loading}
              className={`flex items-center gap-2 px-8 py-3 rounded-xl font-semibold text-white shadow-md transition-all ${
                loading
                  ? "bg-slate-400 cursor-not-allowed"
                  : "bg-indigo-600 hover:bg-indigo-700 hover:shadow-lg active:scale-95"
              }`}
            >
              {loading ? (
                <>
                  <Loader2 className="w-5 h-5 animate-spin" />
                  Đang xử lý...
                </>
              ) : (
                <>
                  <RefreshCw className="w-5 h-5" />
                  Sinh Ma Trận - Đặc Tả - Đề
                </>
              )}
            </button>
          </div>
        </motion.div>

        {/* Results Section */}
        <AnimatePresence>
          {(lessonPlan || matrix || specTable || exam) && (
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              className="space-y-8"
            >
              <div className="flex justify-end">
                <button
                  onClick={handleExportWordAll}
                  className="flex items-center gap-2 px-6 py-2.5 bg-blue-600 text-white rounded-xl font-medium hover:bg-blue-700 transition-colors shadow-sm"
                >
                  <FileDown className="w-5 h-5" />
                  Xuất toàn bộ Hồ sơ (Word)
                </button>
              </div>

              <div ref={resultsRef} className="space-y-8">
                {/* Lesson Plan Section */}
                {lessonPlan && (
                  <ResultCard title="PHẦN 1: KẾ HOẠCH BÀI DẠY" content={lessonPlan} onUpdate={setLessonPlan} color="orange" />
                )}

                {/* Matrix Section */}
                {matrix && (
                  <ResultCard title="PHẦN 2: MA TRẬN ĐỀ" content={matrix} onUpdate={setMatrix} color="blue" />
                )}

                {/* Spec Table Section */}
                {specTable && (
                  <ResultCard title="PHẦN 3: BẢNG ĐẶC TẢ" content={specTable} onUpdate={setSpecTable} color="purple" />
                )}

                {/* Exam Section */}
                {exam && (
                  <ResultCard title="PHẦN 4: ĐỀ KIỂM TRA" content={exam} onUpdate={setExam} color="emerald" />
                )}
              </div>
            </motion.div>
          )}
        </AnimatePresence>

        <footer className="pt-8 pb-12 border-t border-slate-200 text-center space-y-6">
          <div className="flex flex-col md:flex-row justify-center items-center gap-4 md:gap-8 text-sm px-4">
            <a 
              href="https://hoangquy.net/san-pham/google-gemini-ai-kem-dung-luong-5tb/"
              target="_blank"
              rel="noopener noreferrer"
              className="text-slate-600 hover:text-indigo-600 transition-colors flex items-center gap-2 bg-slate-50 px-4 py-2 rounded-full border border-slate-100"
            >
              <span className="w-2 h-2 rounded-full bg-indigo-500"></span>
              Nâng cấp Google AI Pro 5TB | Trải nghiệm Gemini Pro & NotebookLM Pro
            </a>
            <a 
              href="https://hoangquy.net/san-pham/google-meet-khong-gioi-han-60-phut/"
              target="_blank"
              rel="noopener noreferrer"
              className="text-slate-600 hover:text-emerald-600 transition-colors flex items-center gap-2 bg-slate-50 px-4 py-2 rounded-full border border-slate-100"
            >
              <span className="w-2 h-2 rounded-full bg-emerald-500"></span>
              Google Meet Không Giới Hạn Thời Gian
            </a>
          </div>
          <a 
            href="https://hoangquy.net/"
            target="_blank"
            rel="noopener noreferrer"
            className="inline-flex items-center gap-2 text-blue-600 hover:text-blue-800 font-medium transition-colors"
          >
            HoangQuy.Net
          </a>
        </footer>
      </div>
    </div>
  );
}

const transformSvgProps = (props: any) => {
  const { node, ...rest } = props;
  const newProps: any = {};
  for (const key in rest) {
    if (key.includes('-') && !key.startsWith('data-') && !key.startsWith('aria-')) {
      const camelKey = key.replace(/-([a-z])/g, (g) => g[1].toUpperCase());
      newProps[camelKey] = rest[key];
    } else if (key === 'class') {
      newProps.className = rest[key];
    } else if (key === 'viewbox') {
      newProps.viewBox = rest[key];
    } else {
      newProps[key] = rest[key];
    }
  }
  return newProps;
};

function SvgChild({ tag: Tag, ...props }: { tag: string; [key: string]: any }) {
  const isSvg = useContext(SvgContext);
  const transformed = transformSvgProps(props);
  if (isSvg) {
    return <Tag {...transformed} />;
  }
  return (
    <svg className="inline-block overflow-visible align-middle" width={transformed.width || "100%"} height={transformed.height || "auto"}>
      <Tag {...transformed} />
    </svg>
  );
}

function ResultCard({ title, content, onUpdate, color }: { title: string, content: string, onUpdate: (val: string) => void, color: "blue" | "purple" | "emerald" | "orange" }) {
  const [copied, setCopied] = useState(false);
  const [isEditing, setIsEditing] = useState(false);
  const [editContent, setEditContent] = useState(content);
  const containerRef = useRef<HTMLDivElement>(null);

  const handleCopy = () => {
    navigator.clipboard.writeText(content);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const handleSave = () => {
    onUpdate(editContent);
    setIsEditing(false);
  };

  const handleExportExcel = () => {
    if (!containerRef.current) return;
    
    const table = containerRef.current.querySelector("table");
    if (!table) {
      alert("Không tìm thấy bảng để xuất.");
      return;
    }

    const wb = XLSX.utils.table_to_book(table, { raw: true });
    XLSX.writeFile(wb, `${title.replace(/[:/\\?%*|"<>]/g, "_")}.xlsx`);
  };

  const handleExportWord = async () => {
    if (!containerRef.current) return;
    
    const processedHtml = await processHtmlForDocx(containerRef.current);
    const isLandscape = title.toUpperCase().includes("PHẦN 2") || title.toUpperCase().includes("PHẦN 3");
    
    const headerSingle = `<!DOCTYPE html><html><head><meta charset="utf-8">
    <style>
      * { font-family: 'Times New Roman', Times, serif !important; }
      body { font-size: 12pt; line-height: 1.2; }
      table { border-collapse: collapse; width: 100%; border: 1px solid black; }
      th, td { border: 1px solid black; padding: 2px; text-align: left; vertical-align: top; }
      p { margin: 0; padding: 0; }
    </style>
    </head><body>`;
    const footer = "</body></html>";
    
    const htmlContent = `<h2 style="text-align: center; color: #1e3a8a; font-size: 16pt; text-transform: uppercase; margin-bottom: 20px;">${title}</h2>` + processedHtml;
    const sourceHTML = headerSingle + htmlContent.replace(/&nbsp;/g, ' ') + footer;
    
    try {
      const options: any = {};
      if (isLandscape) {
        options.orientation = 'landscape';
      }
      const blob = await asBlob(sourceHTML, options) as Blob;
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${title.replace(/[:/\\?%*|"<>]/g, "_")}.docx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    } catch (error) {
      console.error("Export to DOCX failed:", error);
      alert("Đã xảy ra lỗi khi xuất file Word. Vui lòng thử lại.");
    }
  };

  const hasTable = content.toLowerCase().includes("<table") || content.toLowerCase().includes("|---|");

  const colorClasses = {
    blue: "border-blue-200 bg-blue-50 text-blue-900",
    purple: "border-purple-200 bg-purple-50 text-purple-900",
    emerald: "border-emerald-200 bg-emerald-50 text-emerald-900",
    orange: "border-orange-200 bg-orange-50 text-orange-900",
  };

  const headerColors = {
    blue: "text-blue-700",
    purple: "text-purple-700",
    emerald: "text-emerald-700",
    orange: "text-orange-700",
  };

  return (
    <motion.div 
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden"
    >
      <div className={`px-6 py-4 border-b ${colorClasses[color]} bg-opacity-30 flex justify-between items-center`}>
        <h2 className={`text-xl font-bold ${headerColors[color]} flex items-center gap-2`}>
          <FileText className="w-5 h-5" />
          {title}
        </h2>
        <div className="flex items-center gap-2">
          <button
            onClick={handleExportWord}
            className="p-2 rounded-lg transition-colors hover:bg-white/50 text-slate-600"
            title="Xuất sang Word"
          >
            <FileDown className="w-5 h-5" />
          </button>
          {hasTable && (
            <button
              onClick={handleExportExcel}
              className="p-2 rounded-lg transition-colors hover:bg-white/50 text-slate-600"
              title="Xuất sang Excel/Trang tính"
            >
              <FileSpreadsheet className="w-5 h-5" />
            </button>
          )}
          <button
            onClick={() => {
              if (isEditing) handleSave();
              else setIsEditing(true);
            }}
            className={`p-2 rounded-lg transition-colors ${
              isEditing ? "bg-indigo-100 text-indigo-700" : "hover:bg-white/50 text-slate-600"
            }`}
            title={isEditing ? "Lưu chỉnh sửa" : "Chỉnh sửa nội dung"}
          >
            {isEditing ? <Save className="w-5 h-5" /> : <Edit2 className="w-5 h-5" />}
          </button>
          <button
            onClick={handleCopy}
            className={`p-2 rounded-lg transition-colors ${
              copied ? "bg-green-100 text-green-700" : "hover:bg-white/50 text-slate-600"
            }`}
            title="Sao chép nội dung"
          >
            {copied ? <Check className="w-5 h-5" /> : <Copy className="w-5 h-5" />}
          </button>
        </div>
      </div>
      <div ref={containerRef} className="p-6 overflow-x-auto prose prose-slate max-w-none">
        {isEditing ? (
          <textarea
            value={editContent}
            onChange={(e) => setEditContent(e.target.value)}
            className="w-full h-[500px] p-4 rounded-xl border border-slate-200 bg-slate-50 font-mono text-sm outline-none focus:ring-2 focus:ring-indigo-500"
          />
        ) : (
          <ReactMarkdown 
            remarkPlugins={[remarkGfm, [remarkMath, { singleDollar: true }]]} 
            rehypePlugins={[rehypeKatex, rehypeRaw]}
            components={{
              svg: (props) => (
                <SvgContext.Provider value={true}>
                  <svg {...transformSvgProps(props)} />
                </SvgContext.Provider>
              ),
              line: (props) => <SvgChild tag="line" {...props} />,
              rect: (props) => <SvgChild tag="rect" {...props} />,
              path: (props) => <SvgChild tag="path" {...props} />,
              g: (props) => <SvgChild tag="g" {...props} />,
              polygon: (props) => <SvgChild tag="polygon" {...props} />,
              polyline: (props) => <SvgChild tag="polyline" {...props} />,
              ellipse: (props) => <SvgChild tag="ellipse" {...props} />,
              image: (props) => <SvgChild tag="image" {...props} />,
              defs: (props) => <SvgChild tag="defs" {...props} />,
              use: (props) => <SvgChild tag="use" {...props} />,
              text: (props) => {
                const isSvg = useContext(SvgContext);
                return isSvg ? <text {...transformSvgProps(props)} /> : <span {...transformSvgProps(props)} />;
              },
              circle: (props) => {
                const isSvg = useContext(SvgContext);
                return isSvg ? <circle {...transformSvgProps(props)} /> : <span className="inline-block border border-current rounded-full px-1 mx-1" {...transformSvgProps(props)} />;
              }
            }}
          >
            {content}
          </ReactMarkdown>
        )}
      </div>
    </motion.div>
  );
}
