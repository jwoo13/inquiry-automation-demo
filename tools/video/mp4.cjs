/**
 * 아주 작은 MP4 묶개 — H.264 영상 트랙 하나(소리 없음, 고정 프레임 속도)를 일반 MP4로 씁니다.
 * 웹 브라우저 WebCodecs(VideoEncoder, avc 형식)가 내놓는 조각과 avcC 설명을 그대로 받습니다.
 * moov를 앞에 두어(faststart) 웹에서도 바로 재생되고, 길이와 탐색 정보가 정확합니다.
 */
const fs = require('fs');

const u8 = n => Buffer.from([n & 255]);
const u16 = n => { const b = Buffer.alloc(2); b.writeUInt16BE(n); return b; };
const u32 = n => { const b = Buffer.alloc(4); b.writeUInt32BE(n >>> 0); return b; };
const str = s => Buffer.from(s, 'latin1');
const box = (type, ...parts) => { const body = Buffer.concat(parts); return Buffer.concat([u32(8 + body.length), str(type), body]); };
const full = (type, version, flags, ...parts) => box(type, u8(version), u8(flags >> 16), u8(flags >> 8), u8(flags), ...parts);
const MATRIX = Buffer.concat([0x00010000, 0, 0, 0, 0x00010000, 0, 0, 0, 0x40000000].map(u32));

/**
 * @param {string} file 저장할 경로
 * @param {{width:number,height:number,fps:number,avcC:Buffer,samples:{data:Buffer,key:boolean}[]}} v
 */
function writeMp4(file, { width, height, fps, avcC, samples }) {
  const n = samples.length;
  const durationMs = Math.round(n * 1000 / fps);
  const keys = samples.map((s, i) => s.key ? i + 1 : 0).filter(Boolean);

  const moov = mdatOffset => box('moov',
    full('mvhd', 0, 0, u32(0), u32(0), u32(1000), u32(durationMs), u32(0x00010000), u16(0x0100), Buffer.alloc(10), MATRIX, Buffer.alloc(24), u32(2)),
    box('trak',
      full('tkhd', 0, 3, u32(0), u32(0), u32(1), u32(0), u32(durationMs), Buffer.alloc(8), u16(0), u16(0), u16(0), u16(0), MATRIX, u32(width << 16), u32(height << 16)),
      box('mdia',
        full('mdhd', 0, 0, u32(0), u32(0), u32(fps), u32(n), u16(0x55c4), u16(0)),
        full('hdlr', 0, 0, u32(0), str('vide'), Buffer.alloc(12), str('VideoHandler\0')),
        box('minf',
          full('vmhd', 0, 1, u16(0), u16(0), u16(0), u16(0)),
          box('dinf', full('dref', 0, 0, u32(1), full('url ', 0, 1))),
          box('stbl',
            full('stsd', 0, 0, u32(1), box('avc1',
              Buffer.alloc(6), u16(1), u16(0), u16(0), Buffer.alloc(12), u16(width), u16(height),
              u32(0x00480000), u32(0x00480000), u32(0), u16(1), Buffer.alloc(32), u16(0x0018), u16(0xffff),
              box('avcC', avcC))),
            full('stts', 0, 0, u32(1), u32(n), u32(1)),
            full('stss', 0, 0, u32(keys.length), ...keys.map(u32)),
            full('stsc', 0, 0, u32(1), u32(1), u32(n), u32(1)),
            full('stsz', 0, 0, u32(0), u32(n), ...samples.map(s => u32(s.data.length))),
            full('stco', 0, 0, u32(1), u32(mdatOffset)),
          ),
        ),
      ),
    ),
  );

  const ftyp = box('ftyp', str('isom'), u32(0x200), str('isom'), str('iso2'), str('avc1'), str('mp41'));
  const moovSize = moov(0).length;
  const mdatOffset = ftyp.length + moovSize + 8;
  const dataLen = samples.reduce((a, s) => a + s.data.length, 0);
  const fd = fs.openSync(file, 'w');
  fs.writeSync(fd, ftyp);
  fs.writeSync(fd, moov(mdatOffset));
  fs.writeSync(fd, Buffer.concat([u32(8 + dataLen), str('mdat')]));
  for (const s of samples) fs.writeSync(fd, s.data);
  fs.closeSync(fd);
}

module.exports = { writeMp4 };
