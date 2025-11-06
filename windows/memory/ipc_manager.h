#pragma once

#include <cstdint>
#include <string>
#include <memory>
#include <unordered_map>
#include <vector>
#include <mutex>
#include <thread>
#include <atomic>
#include <chrono>
#include <algorithm>

#include "ipc_shared_memory.h"
#include "webview_message_data.h"

class IpcListener {
public:
  virtual ~IpcListener() = default;
  virtual void OnIpcMessage(const WebviewMessageData& msg) = 0;
};

class IpcManager {
public:
  static IpcManager& Instance() {
    static IpcManager inst;
    return inst;
  }

  struct Endpoint {
    std::wstring toDartName;
    std::wstring toNativeName;

    std::unique_ptr<RingWriter> writer;
    std::unique_ptr<RingReader> reader;

    std::vector<IpcListener*> listeners;

    uint64_t nextId = 0;

    uint32_t intervalMs = 5;
    std::chrono::steady_clock::time_point nextReadAt;
  };


  void RegisterEndpoint(int64_t key,
                        const std::wstring& toDartName,
                        const std::wstring& toNativeName,
                        uint64_t capacityBytes,
                        uint32_t intervalMs,
                        IpcListener* listener) {
    auto toDartRing   = MappedRing::Create(toDartName,   capacityBytes);
    auto toNativeRing = MappedRing::Create(toNativeName, capacityBytes);

    auto ep = std::make_shared<Endpoint>();
    ep->toDartName   = toDartName;
    ep->toNativeName = toNativeName;
    ep->writer = std::make_unique<RingWriter>(std::move(toDartRing));   // só escrita
    ep->reader = std::make_unique<RingReader>(std::move(toNativeRing)); // só leitura
    ep->intervalMs = intervalMs > 0 ? intervalMs : 5;
    ep->nextReadAt = std::chrono::steady_clock::now();
    if (listener) {
      ep->listeners.push_back(listener);
    }

    {
      std::lock_guard<std::mutex> lock(mutex_);
      endpoints_[key] = ep;
    }

    EnsureThreadStarted();
  }

  void UnregisterEndpoint(int64_t key, IpcListener* listener) {
    std::lock_guard<std::mutex> lock(mutex_);
    auto it = endpoints_.find(key);
    if (it == endpoints_.end()) return;
    auto& ep = it->second;
    auto& vec = ep->listeners;
    vec.erase(std::remove(vec.begin(), vec.end(), listener), vec.end());
    if (vec.empty()) {
      endpoints_.erase(it);
    }
  }

  bool Send(int64_t key, const WebviewMessageData& msg) {
    std::shared_ptr<Endpoint> ep;
    {
      std::lock_guard<std::mutex> lock(mutex_);
      auto it = endpoints_.find(key);
      if (it == endpoints_.end()) return false;
      ep = it->second;
    }

    const std::string json = msg.ToJsonString();
    uint64_t id   = ++ep->nextId;
    uint64_t tsNs = static_cast<uint64_t>(
        std::chrono::duration_cast<std::chrono::nanoseconds>(
            std::chrono::steady_clock::now().time_since_epoch())
            .count());

    return ep->writer->Write(
        1, 0, id, tsNs,
        reinterpret_cast<const uint8_t*>(json.data()),
        static_cast<uint32_t>(json.size()));
  }

  void SetEndpointInterval(int64_t key, uint32_t intervalMs) {
    std::lock_guard<std::mutex> lock(mutex_);
    auto it = endpoints_.find(key);
    if (it == endpoints_.end()) return;
    it->second->intervalMs = intervalMs > 0 ? intervalMs : 5;
  }

  void Shutdown() {
    bool expected = true;
    if (running_.compare_exchange_strong(expected, false)) {
      if (thread_.joinable()) {
        thread_.join();
      }
    }
    std::lock_guard<std::mutex> lock(mutex_);
    endpoints_.clear();
  }

  IpcManager(const IpcManager&) = delete;

private:
  IpcManager() = default;
  ~IpcManager() {
    Shutdown();
  }

  IpcManager& operator=(const IpcManager&) = delete;

  void EnsureThreadStarted() {
    bool expected = false;
    if (running_.compare_exchange_strong(expected, true)) {
      thread_ = std::thread(&IpcManager::PollLoop, this);
    }
  }

  void PollLoop() {
    using namespace std::chrono;
    while (running_) {
      const auto now = steady_clock::now();

      std::vector<std::shared_ptr<Endpoint>> snapshot;
      {
        std::lock_guard<std::mutex> lock(mutex_);
        snapshot.reserve(endpoints_.size());
        for (auto& [k, ep] : endpoints_) {
          snapshot.push_back(ep);
        }
      }

      milliseconds minSleep(5);
      bool hasDeadline = false;

      for (auto& ep : snapshot) {
        if (!ep || !ep->reader) continue;

        if (now >= ep->nextReadAt) {
          auto batch = ep->reader->ReadBatch(5000);
          for (auto& [meta, payload] : batch) {
            std::string json(payload.begin(), payload.end());
            try {
              WebviewMessageData msg = WebviewMessageData::FromJsonString(json);
              for (auto* listener : ep->listeners) {
                if (listener) {
                  listener->OnIpcMessage(msg);
                }
              }
            } catch (...) {
              // ignore erros de parse
            }
          }

          ep->nextReadAt = now + milliseconds(ep->intervalMs);
        }

        auto remaining = duration_cast<milliseconds>(ep->nextReadAt - now);
        if (remaining.count() < 1) remaining = milliseconds(1);

        if (!hasDeadline || remaining < minSleep) {
          minSleep = remaining;
          hasDeadline = true;
        }
      }

      if (!hasDeadline) {
        minSleep = milliseconds(5);
      }
      std::this_thread::sleep_for(minSleep);
    }
  }

  std::mutex mutex_;
  std::unordered_map<int64_t, std::shared_ptr<Endpoint>> endpoints_;
  std::atomic<bool> running_{false};
  std::thread thread_;
};
