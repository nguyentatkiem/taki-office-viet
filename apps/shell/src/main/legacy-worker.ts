/**
 * Luồng worker chuyển tệp cũ/ODF → OOXML: phân tích đầu vào không tin cậy ngoài luồng chính của Main,
 * có giới hạn bộ nhớ và thời gian (do runIsolated đặt), để tệp lớn/hỏng không làm treo ứng dụng.
 */
import { serveLegacyWorker } from "@taki/legacy-import";

serveLegacyWorker();
