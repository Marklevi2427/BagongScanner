const LoadingSpinner = () => {
  return (
    <div className="flex flex-col items-center justify-center gap-3 p-6">
      <div className="h-15 w-15 animate-spin rounded-full border-4 border-blue-100 border-t-blue-600" />
      <p className="text-sm text-gray-500"></p>
    </div>
  );
};

export default LoadingSpinner;
