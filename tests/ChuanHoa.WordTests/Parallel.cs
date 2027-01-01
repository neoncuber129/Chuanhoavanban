// Mỗi lớp test mở một tiến trình Word riêng nên chạy song song được.
[assembly: Xunit.CollectionBehavior(MaxParallelThreads = 5)]
