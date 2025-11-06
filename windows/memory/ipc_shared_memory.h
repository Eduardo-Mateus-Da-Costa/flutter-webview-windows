#pragma once

#include <windows.h>
#include <cstdint>
#include <string>
#include <vector>
#include <memory>
#include <stdexcept>
#include <cstring>

#pragma pack(push, 1)
struct ShmHeader {
  uint32_t magic;     // 0x53484D52
  uint16_t version;   // 1
  uint16_t reserved;  // 0
  uint64_t capacity;  // tamanho da área de dados (em bytes)
  uint64_t head;      // write ptr
  uint64_t tail;      // read ptr
  uint64_t dropped;   // msgs descartadas
  uint64_t flags;     // reservado
  uint8_t  pad[16];   // padding até 64 bytes
};
#pragma pack(pop)

static_assert(sizeof(ShmHeader) == 64, "ShmHeader must be 64 bytes");

class MappedRing {
public:
  static std::unique_ptr<MappedRing> Create(const std::wstring& name,
                                            uint64_t capacity_bytes) {
    const uint64_t total_size = sizeof(ShmHeader) + capacity_bytes;

    HANDLE hMap = ::CreateFileMappingW(
        INVALID_HANDLE_VALUE,
        nullptr,
        PAGE_READWRITE,
        static_cast<DWORD>(total_size >> 32),
        static_cast<DWORD>(total_size & 0xFFFFFFFFu),
        name.c_str());

    if (!hMap) {
      throw std::runtime_error("CreateFileMappingW failed");
    }

    void* base = ::MapViewOfFile(hMap, FILE_MAP_ALL_ACCESS, 0, 0, 0);
    if (!base) {
      ::CloseHandle(hMap);
      throw std::runtime_error("MapViewOfFile failed");
    }

    std::memset(base, 0, static_cast<size_t>(total_size));

    auto hdr  = reinterpret_cast<ShmHeader*>(base);
    auto data = reinterpret_cast<uint8_t*>(base) + sizeof(ShmHeader);

    hdr->magic    = 0x53484D52;
    hdr->version  = 1;
    hdr->reserved = 0;
    hdr->capacity = capacity_bytes;
    hdr->head     = 0;
    hdr->tail     = 0;
    hdr->dropped  = 0;
    hdr->flags    = 0;

    return std::unique_ptr<MappedRing>(
        new MappedRing(hMap, reinterpret_cast<uint8_t*>(base), hdr, data));
  }

  ~MappedRing() {
    if (base_) {
      ::UnmapViewOfFile(base_);
      base_ = nullptr;
    }
    if (hMap_) {
      ::CloseHandle(hMap_);
      hMap_ = nullptr;
    }
  }

  MappedRing(const MappedRing&) = delete;
  MappedRing& operator=(const MappedRing&) = delete;

  MappedRing(MappedRing&& other) noexcept { *this = std::move(other); }
  MappedRing& operator=(MappedRing&& other) noexcept {
    if (this != &other) {
      std::swap(hMap_, other.hMap_);
      std::swap(base_, other.base_);
      std::swap(hdr_,  other.hdr_);
      std::swap(data_, other.data_);
    }
    return *this;
  }

  [[nodiscard]] bool IsValid() const { return base_ != nullptr; }
  [[nodiscard]] ShmHeader* header() const { return hdr_; }
  [[nodiscard]] uint8_t*   data()   const { return data_; }
  [[nodiscard]] uint64_t   capacity() const { return hdr_ ? hdr_->capacity : 0; }

private:
  MappedRing(HANDLE hMap, uint8_t* base, ShmHeader* hdr, uint8_t* data)
      : hMap_(hMap), base_(base), hdr_(hdr), data_(data) {}

  HANDLE   hMap_  = nullptr;
  uint8_t* base_  = nullptr;
  ShmHeader* hdr_ = nullptr;
  uint8_t* data_  = nullptr;
};

#pragma pack(push, 1)
struct MsgHeader {
  uint32_t total_len;
  uint16_t type;
  uint16_t flags;
  uint64_t id;
  uint64_t ts_ns;
};
#pragma pack(pop)

class RingReader {
public:
  explicit RingReader(std::unique_ptr<MappedRing> ring)
      : ring_(std::move(ring)) {}

  using Message = std::pair<MsgHeader, std::vector<uint8_t>>;

  std::vector<Message> ReadBatch(int maxMsgs) {
    std::vector<Message> out;
    if (!ring_ || !ring_->IsValid()) return out;

    ShmHeader& hdr = *ring_->header();
    const uint64_t cap  = hdr.capacity;
    uint64_t head = hdr.head;
    uint64_t tail = hdr.tail;

    if (tail == head) {
      return out; // nada
    }

    int count = 0;
    while (count < maxMsgs && tail < head) {
      MsgHeader mh = ReadMsgHeader(tail, cap);
      if (mh.total_len < kHeaderSize || mh.total_len > cap) {
        // corrompeu
        ZeroBytes(tail, static_cast<uint32_t>(head - tail), cap);
        StoreTail(head);
        break;
      }

      const uint32_t payloadLen = mh.total_len - kHeaderSize;
      std::vector<uint8_t> buf(payloadLen);
      ReadBytes(tail + kHeaderSize, payloadLen, cap, buf.data());

      out.emplace_back(mh, std::move(buf));

      ZeroBytes(tail, mh.total_len, cap);

      tail += mh.total_len;
      ++count;
    }

    StoreTail(tail);
    return out;
  }

private:
  std::unique_ptr<MappedRing> ring_;
  static constexpr uint32_t kHeaderSize = 4 + 2 + 2 + 8 + 8;

  void StoreTail(uint64_t v) {
    ring_->header()->tail = v;
  }

  MsgHeader ReadMsgHeader(uint64_t off, uint64_t cap) {
    std::vector<uint8_t> bytes(kHeaderSize);
    ReadBytes(off, kHeaderSize, cap, bytes.data());

    MsgHeader mh{};
    const uint8_t* b = bytes.data();
    std::memcpy(&mh.total_len, b + 0,  4);
    std::memcpy(&mh.type,      b + 4,  2);
    std::memcpy(&mh.flags,     b + 6,  2);
    std::memcpy(&mh.id,        b + 8,  8);
    std::memcpy(&mh.ts_ns,     b + 16, 8);
    return mh;
  }

  void ReadBytes(uint64_t off, uint32_t len, uint64_t cap, uint8_t* out) {
    const uint64_t p = off % cap;
    const uint32_t first = (len < (cap - p)) ? len : static_cast<uint32_t>(cap - p);
    std::memcpy(out, ring_->data() + p, first);
    if (first < len) {
      std::memcpy(out + first, ring_->data(), len - first);
    }
  }

  void ZeroBytes(uint64_t off, uint32_t len, uint64_t cap) {
    const uint64_t p = off % cap;
    const uint32_t first = (len < (cap - p)) ? len : static_cast<uint32_t>(cap - p);
    std::memset(ring_->data() + p, 0, first);
    if (first < len) {
      std::memset(ring_->data(), 0, len - first);
    }
  }
};

class RingWriter {
public:
  explicit RingWriter(std::unique_ptr<MappedRing> ring)
      : ring_(std::move(ring)) {}

  bool Write(int type, int flags, uint64_t id, uint64_t tsNs,
             const uint8_t* payload, uint32_t payloadLen) {
    if (!ring_ || !ring_->IsValid()) return false;

    ShmHeader& hdr = *ring_->header();
    const uint64_t cap = hdr.capacity;

    const uint32_t msgLen = kHeaderSize + payloadLen;
    const uint32_t total  = Align8(msgLen);
    const uint64_t head   = hdr.head;
    const uint64_t tail   = hdr.tail;
    const uint64_t used   = head - tail;
    const uint64_t free   = cap - used;

    if (free < total) {
      hdr.dropped += 1;
      return false;
    }

    MsgHeader h{};
    h.total_len = total;
    h.type      = static_cast<uint16_t>(type);
    h.flags     = static_cast<uint16_t>(flags);
    h.id        = id;
    h.ts_ns     = tsNs;

    CopyIn(head, reinterpret_cast<const uint8_t*>(&h), kHeaderSize);
    if (payloadLen > 0) {
      CopyIn(head + kHeaderSize, payload, payloadLen);
    }

    const uint32_t pad = total - msgLen;
    if (pad > 0) {
      std::vector<uint8_t> zeros(pad, 0);
      CopyIn(head + msgLen, zeros.data(), pad);
    }

    hdr.head = head + total;
    return true;
  }

private:
  std::unique_ptr<MappedRing> ring_;
  static constexpr uint32_t kHeaderSize = 4 + 2 + 2 + 8 + 8;

  static uint32_t Align8(uint32_t x) { return (x + 7u) & ~7u; }

  void CopyIn(uint64_t off, const uint8_t* src, uint32_t len) {
    ShmHeader& hdr = *ring_->header();
    const uint64_t cap = hdr.capacity;
    const uint64_t p = off % cap;
    const uint32_t first = (len < (cap - p)) ? len : static_cast<uint32_t>(cap - p);

    std::memcpy(ring_->data() + p, src, first);
    if (first < len) {
      std::memcpy(ring_->data(), src + first, len - first);
    }
  }
};
