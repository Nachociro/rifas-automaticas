import { useState } from "react";
import { ImageUploader } from "@/components/ImageUploader";
import { RaffleEditor } from "@/components/RaffleEditor";

const Index = () => {
  const [uploadedImage, setUploadedImage] = useState<string | null>(null);

  const handleImageUpload = (imageUrl: string) => {
    setUploadedImage(imageUrl);
  };

  const handleBack = () => {
    setUploadedImage(null);
  };

  return (
    <>
      {uploadedImage ? (
        <RaffleEditor imageUrl={uploadedImage} onBack={handleBack} />
      ) : (
        <ImageUploader onImageUpload={handleImageUpload} />
      )}
    </>
  );
};

export default Index;
