// A minimal C++14 stand-in for Rust's `Option<T>`.
//
// docx-rs models optional element attributes as `Option<T>`; keeping the same
// shape makes the ports line-by-line comparable.
//
// Unlike a naive `bool + T` pair, the value lives in an uninitialised buffer and
// is only constructed when present. That matters a lot for this model: a
// `RunProperty` holds ~20 optionals, several of them large (`Maybe<RunFonts>` is
// nine strings wide), and most are unset. `Option<T>` costs one discriminant
// write when empty and so does this class, whereas always constructing `T`
// made construction measurably slower than the Rust original.
#pragma once

#include <new>
#include <type_traits>
#include <utility>

namespace docx {

template <class T>
class Maybe {
 public:
  Maybe() noexcept : has_(false) {}
  Maybe(const T& value) : has_(true) { new (&storage_) T(value); }
  Maybe(T&& value) : has_(true) { new (&storage_) T(std::move(value)); }

  Maybe(const Maybe& other) : has_(other.has_) {
    if (has_) {
      new (&storage_) T(other.get());
    }
  }
  // The noexcept specification has to propagate from T: without it, containers
  // of types built from Maybe (Paragraph, DocumentChild, …) are not
  // nothrow-movable, and std::vector falls back to copying on reallocation
  // instead of moving. This alone was the dominant cost of building a document.
  Maybe(Maybe&& other) noexcept(std::is_nothrow_move_constructible<T>::value)
      : has_(other.has_) {
    if (has_) {
      new (&storage_) T(std::move(other.get()));
    }
  }

  Maybe& operator=(const Maybe& other) {
    if (this == &other) {
      return *this;
    }
    if (has_ && other.has_) {
      get() = other.get();
    } else if (other.has_) {
      new (&storage_) T(other.get());
      has_ = true;
    } else {
      reset();
    }
    return *this;
  }

  Maybe& operator=(Maybe&& other) noexcept(std::is_nothrow_move_constructible<T>::value &&
                                           std::is_nothrow_move_assignable<T>::value) {
    if (this == &other) {
      return *this;
    }
    if (has_ && other.has_) {
      get() = std::move(other.get());
    } else if (other.has_) {
      new (&storage_) T(std::move(other.get()));
      has_ = true;
    } else {
      reset();
    }
    return *this;
  }

  ~Maybe() { reset(); }

  Maybe& operator=(const T& value) {
    if (has_) {
      get() = value;
    } else {
      new (&storage_) T(value);
      has_ = true;
    }
    return *this;
  }
  Maybe& operator=(T&& value) {
    if (has_) {
      get() = std::move(value);
    } else {
      new (&storage_) T(std::move(value));
      has_ = true;
    }
    return *this;
  }

  bool has() const noexcept { return has_; }
  explicit operator bool() const noexcept { return has_; }

  const T& get() const { return *reinterpret_cast<const T*>(&storage_); }
  T& get() { return *reinterpret_cast<T*>(&storage_); }
  const T& operator*() const { return get(); }
  T& operator*() { return get(); }
  const T* operator->() const { return &get(); }
  T* operator->() { return &get(); }

  /// Value, or `fallback` when unset (mirrors `Option::unwrap_or`).
  const T& value_or(const T& fallback) const { return has_ ? get() : fallback; }

  void reset() noexcept {
    if (has_) {
      get().~T();
      has_ = false;
    }
  }

 private:
  bool has_;
  typename std::aligned_storage<sizeof(T), alignof(T)>::type storage_;
};

}  // namespace docx
