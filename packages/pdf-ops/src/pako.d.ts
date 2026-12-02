/** Kiểu tối thiểu cho pako 1.0.11 (chỉ phần được dùng: Inflate theo luồng để giới hạn đầu ra). */
declare module "pako" {
  export class Inflate {
    constructor(opts?: { raw?: boolean; chunkSize?: number; windowBits?: number });
    push(data: Uint8Array, mode?: boolean | number): boolean;
    onData: (chunk: Uint8Array) => void;
    onEnd: (status: number) => void;
    err: number;
    msg: string;
  }
  const pako: { Inflate: typeof Inflate };
  export default pako;
}
