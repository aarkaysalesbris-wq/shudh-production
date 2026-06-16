import { useState } from "react";
import * as XLSX from "xlsx";

const BRANCH = "MELBOURNE";
const WAREHOUSE = "EPPING";
const LOCATION = "MAIN";
const REASON_CODE = "ADJUSTMENT";

const BULK_ITEMS = [
  { id: "SHUDH01", name: "Shudh Moong Chilka Dal 20Kg", bulkKg: 20 },
  { id: "SHUDH067", name: "Shudh Cloves 1kg", bulkKg: 1 },
  { id: "SHUDH070", name: "Shudh Chana Dal 25kg", bulkKg: 25 },
  { id: "SHUDH071", name: "Shudh Black Eyed Beans 25kg", bulkKg: 25 },
  { id: "SHUDH072", name: "Shudh Urad Dal 20kg", bulkKg: 20 },
  { id: "SHUDH073", name: "Shudh Moong Dal 25kg", bulkKg: 25 },
  { id: "SHUDH074", name: "Shudh Toor Dal 20kg", bulkKg: 20 },
  { id: "SHUDH078", name: "Shudh Urad Chilka Dal 20Kg", bulkKg: 20 },
  { id: "SHUDH087", name: "Shudh Urad dal Gota 25kg", bulkKg: 25 },
  { id: "SHUDH088", name: "Shudh Red Whole Lentils (Brown) 25kg", bulkKg: 25 },
  { id: "SHUDH1002", name: "Shudh Toor Dal 22kg", bulkKg: 22 },
  { id: "SHUDH1003", name: "Shudh Kabuli Chikpeas 9mm(Dal) 25Kg", bulkKg: 25 },
  { id: "SHUDH1004", name: "Shudh Blue Peas (Dal)25Kg", bulkKg: 25 },
  { id: "SHUDH1005", name: "Shudh Masoor Gota 25kg", bulkKg: 25 },
  { id: "SHUDH1008", name: "Shudh Moong Berkin (B) 25kg", bulkKg: 25 },
  { id: "SHUDH1009", name: "Shudh Moong Celera 25kg", bulkKg: 25 },
  { id: "SHUDH1010", name: "Shudh Black Urad Dal 20kg", bulkKg: 20 },
  { id: "SHUDH1012", name: "Shudh Light Kidney Beans 25Kg", bulkKg: 25 },
  { id: "SHUDH184", name: "Shudh Cranberry beans 25kg", bulkKg: 25 },
  { id: "SHUDH205", name: "Shudh Massor Whole Lentils 25kg", bulkKg: 25 },
  { id: "SHUDH210", name: "Adzuki Bean 25kg", bulkKg: 25 },
  { id: "SHUDH212", name: "Shudh Coriander Whole 20kg (Bag)", bulkKg: 20 },
  { id: "SHUDH213", name: "Shudh Green Fennel Seeds (Souff) 20kg Bag", bulkKg: 20 },
  { id: "SHUDH238", name: "Shudh Horse Gram 20kg", bulkKg: 20 },
  { id: "SHUDH239", name: "Shudh Moth Dal 20Kg", bulkKg: 20 },
  { id: "SHUDH288", name: "Shudh Linseed 25kg", bulkKg: 25 },
  { id: "SHUDH289", name: "Shudh Linseed 15kg BAG", bulkKg: 15 },
  { id: "SHUDH298", name: "Shudh Cumin Whole 25Kg", bulkKg: 25 },
  { id: "SHUDH314", name: "Shudh Aniseed Star whole 10kg", bulkKg: 10 },
  { id: "SHUDH316", name: "Shudh Black Pepper Whole 20kg", bulkKg: 20 },
  { id: "SHUDH318", name: "Shudh Cinnamon Quills 10kg", bulkKg: 10 },
  { id: "SHUDH329", name: "Shudh Kalounji Onion Seeds 25Kg", bulkKg: 25 },
  { id: "SHUDH352", name: "Shudh Kabuli Chikpeas (12MM) 20kg", bulkKg: 20 },
  { id: "SHUDH405", name: "Shudh Desi Chickpeas Tyson Bulker 1000kg", bulkKg: 1000 },
  { id: "SHUDH407", name: "Shudh Chana Dal Bulker 1000Kg", bulkKg: 1000 },
  { id: "SHUDH408", name: "Shudh Masoor Red Split lentil Bulker 1000Kg", bulkKg: 1000 },
  { id: "SHUDH409", name: "Shudh Red Lentil Whole Baulker 1000Kg", bulkKg: 1000 },
  { id: "SHUDH410", name: "Shudh White peas 25kg", bulkKg: 25 },
  { id: "SHUDH412", name: "Shudh Fenugreek Seeds 25Kg", bulkKg: 25 },
  { id: "SHUDH413", name: "Shudh Mustard Seeds Black 25Kg", bulkKg: 25 },
  { id: "SHUDH414", name: "Shudh Mustard Seeds Yellow 25Kg", bulkKg: 25 },
  { id: "SHUDH415", name: "Shudh Navrang Mukhwas 20kg", bulkKg: 20 },
  { id: "SHUDH416", name: "Shudh Green Mukhwas 20Kg", bulkKg: 20 },
  { id: "SHUDH417", name: "Shudh Red Mukhwas 20Kg", bulkKg: 20 },
  { id: "SHUDH418", name: "Shudh Cinnamon Bark 25kg", bulkKg: 25 },
  { id: "SHUDH419", name: "Shudh Charmagaz 20kg", bulkKg: 20 },
  { id: "SHUDH420", name: "Raw Almonds 10Kg", bulkKg: 10 },
  { id: "SHUDH421", name: "Raw Cashews 22.68Kg", bulkKg: 22.68 },
  { id: "SHUDH426", name: "Shudh Urad Gota 20Kg", bulkKg: 20 },
  { id: "SHUDH428", name: "Kabuli Chickpeas 9mm (Bulk Bag)", bulkKg: 1000 },
  { id: "SHUDH429", name: "Shudh Kabuli 10mm 1x 25Kg", bulkKg: 25 },
  { id: "SHUDH430", name: "Shudh Ragi Whole 25kg", bulkKg: 25 },
  { id: "SHUDH469", name: "Shudh Kabuli Chickpeas 25Kg", bulkKg: 25 },
  { id: "SHUDH482", name: "Red Peanut 25kg (Spanish)", bulkKg: 25 },
  { id: "SHUDH483", name: "Raw Peanut 25kg", bulkKg: 25 },
  { id: "SHUDH490", name: "Shudh Peanut in Shell 20kg (Aus)", bulkKg: 20 },
  { id: "SHUDH512", name: "Shudh Fenugreek Seeds 20kg", bulkKg: 20 },
  { id: "SHUDH514", name: "Shudh Whole Wheat 25kg", bulkKg: 25 },
  { id: "SHUDH588", name: "Shudh Cumin Whole 20Kg", bulkKg: 20 },
  { id: "SHUDH706", name: "Shudh Soya Bean 25Kg", bulkKg: 25 },
  { id: "SHUDH878", name: "Shudh Ajwain 20kg", bulkKg: 20 },
  { id: "SHUDH962", name: "Shudh Masoor dal Red Split Lentil 20kg", bulkKg: 20 },
  { id: "SHUDH977", name: "Sesame Seeds 25kg", bulkKg: 25 },
  { id: "SHUDH995", name: "Shudh Dark Kidney Beans 20Kg", bulkKg: 20 },
];

// All packed items from both stock files - description encodes NxSIZE format
const PACKED_ITEMS = [
  // Dal / Legumes (file 1)
  { id: "SHUDH0101", name: "Shudh Moong Masoor Dal 8x 2 kg", cost: 4.67, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH03", name: "Shudh Mix Dal 16x1Kg", cost: 2.12, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH080", name: "Shudh Toor Dal 2x5kg", cost: 12.47, status: "Active", qtyPerCarton: 2, packGrams: 5000 },
  { id: "SHUDH084", name: "Shudh Chana Dal 1x5kg", cost: 4.42, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH085", name: "Shudh Urad Dal 2x5kg", cost: 9.64, status: "Active", qtyPerCarton: 2, packGrams: 5000 },
  { id: "SHUDH086", name: "Shudh Moong Dal 3x5kg (Hold)", cost: 10.76, status: "Inactive", qtyPerCarton: 3, packGrams: 5000 },
  { id: "SHUDH095", name: "Shudh Urad Gota 4x5kg", cost: 13.85, status: "Active", qtyPerCarton: 4, packGrams: 5000 },
  { id: "SHUDH100", name: "Shudh Chana Dal 15x1kg", cost: 1.14, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH1000", name: "Shudh Dark Kidney Beans (Dal) 8x2kg", cost: 4.20, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH1001", name: "Shudh Dark Kidney Beans (Dal) 4x4kg", cost: 9.40, status: "Active", qtyPerCarton: 4, packGrams: 4000 },
  { id: "SHUDH1006", name: "Shudh Blue Peas (Dal) 15x1kg", cost: 1.38, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH1007", name: "Shudh Dark Kidney Beans (Dal) 1x5kg", cost: 11.50, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH1011", name: "Shudh Moong Dal 1x5kg", cost: 9.25, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH102", name: "Shudh Moong Dal 15x1kg", cost: 2.42, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH103", name: "Shudh Moth Bean Dal 16x1kg", cost: 1.39, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH139", name: "Shudh Urad Dal 10 x 2kg", cost: 4.14, status: "Active", qtyPerCarton: 10, packGrams: 2000 },
  { id: "SHUDH145", name: "Shudh Masoor Dal (Red Split Lentils) 15x1kg", cost: 1.47, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH146", name: "Shudh Masoor Dal (Red Split Lentils) 25Kg", cost: 36.00, status: "Active", qtyPerCarton: 1, packGrams: 25000 },
  { id: "SHUDH147", name: "Shudh Masoor Dal (Red Split Lentils) 4x4kg", cost: 4.58, status: "Active", qtyPerCarton: 4, packGrams: 4000 },
  { id: "SHUDH148", name: "Shudh Chana Dal 8x2kg", cost: 2.43, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH150", name: "Shudh Toor Dal 5 x 2kg", cost: 3.80, status: "Active", qtyPerCarton: 5, packGrams: 2000 },
  { id: "SHUDH151", name: "Shudh Tyson Chikpeas 15x1kg", cost: 0.98, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH153", name: "Shudh Urad Dal 10x1kg", cost: 2.07, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH154", name: "Shudh Masoor Dal (Red Split Lentils) 16x1kg", cost: 1.77, status: "Inactive", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH155", name: "Shudh Urad Dal Gota 10x1kg", cost: 2.77, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH156", name: "Shudh Urad Chilka Dal 10x1kg", cost: 1.99, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH157", name: "Shudh Dark Kidney Beans (Dal)16x1kg (hold)", cost: 3.20, status: "Inactive", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH158", name: "Shudh Moong Berkin 15x1kg", cost: 2.05, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH159", name: "Shudh Moong Celera 16x1kg", cost: 2.11, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH16", name: "Shudh Moong Chilka 4x4kg", cost: 8.16, status: "Active", qtyPerCarton: 4, packGrams: 4000 },
  { id: "SHUDH160", name: "Shudh Kabuli Chikpeas (9MM) 15x1kg", cost: 1.76, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH161", name: "Shudh Kabuli Chikpeas (9MM) 8x2kg", cost: 3.50, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH162", name: "Shudh Moong Split Chilka 10 x 1kg", cost: 2.39, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH164", name: "Shudh Masoor Gota (Football) 16 x 1kg", cost: 1.57, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH166", name: "Shudh Black Urad Dal 15x1kg", cost: 1.92, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH167", name: "Shudh Black Urad Dal 8x2kg", cost: 3.67, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH168", name: "Shudh Tyson Chikpeas - 8x2kg", cost: 2.03, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH169", name: "Shudh Tyson Chikpeas (Dal) -1x4kg", cost: 5.00, status: "Inactive", qtyPerCarton: 1, packGrams: 4000 },
  { id: "SHUDH183", name: "Shudh Tyson Chikpeas 1x4Kg", cost: 3.81, status: "Active", qtyPerCarton: 1, packGrams: 4000 },
  { id: "SHUDH185", name: "Shudh Cranberry beans (Borlotti) 16x1kg", cost: 2.93, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH190", name: "Shudh Masoor Dal (Red Split Lentils) 8x2kg", cost: 2.76, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH191", name: "Shudh Moong Dal 8x2kg", cost: 4.83, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH204", name: "Shudh Moong Berkin 8x2kg", cost: 4.06, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH206", name: "Shudh Moong Berkin 1x5kg", cost: 9.35, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH207", name: "Shudh Red Whole Lentils (Brown) 15x1kg", cost: 1.24, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH208", name: "Shudh Langar Dal 15x1kg", cost: 1.73, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH209", name: "Shudh Moong Masoor Dal 16 x 1kg", cost: 1.91, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH215", name: "Shudh Adzuki Beans 16x1kg", cost: 2.82, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH240", name: "Shudh Horse Gram 16X1kg", cost: 1.92, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH241", name: "Shudh Urad Chilka Dal 1x5kg", cost: 9.48, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH309", name: "Shudh Urad Chilka DAL 8x2kg", cost: 4.01, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH323", name: "Shudh Moong Chilka 8x2kg", cost: 5.22, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH335", name: "Shudh Chana Dal 4 kg", cost: 4.53, status: "Active", qtyPerCarton: 1, packGrams: 4000 },
  { id: "SHUDH336", name: "Shudh Light kidney Beans 4kg", cost: 11.89, status: "Active", qtyPerCarton: 1, packGrams: 4000 },
  { id: "SHUDH348", name: "Shudh Toor Dal 7x4kg", cost: 7.84, status: "Active", qtyPerCarton: 7, packGrams: 4000 },
  { id: "SHUDH349", name: "Shudh Kabuli Chickpeas 15x1Kg", cost: 1.49, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH350", name: "Shudh Kabuli Chikpeas (12MM) 16 x 1kg", cost: 3.14, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH351", name: "Shudh Kabuli Chikpeas (12MM) 4x5kg", cost: 8.10, status: "Active", qtyPerCarton: 4, packGrams: 5000 },
  { id: "SHUDH353", name: "Shudh Kabuli Chikpeas (12MM) 10x 2kg", cost: 4.71, status: "Active", qtyPerCarton: 10, packGrams: 2000 },
  { id: "SHUDH354", name: "Shudh Red Whole Lentil Brown 4kg", cost: 4.65, status: "Active", qtyPerCarton: 1, packGrams: 4000 },
  { id: "SHUDH356", name: "Shudh Moong Dal 4 kg", cost: 9.73, status: "Active", qtyPerCarton: 1, packGrams: 4000 },
  { id: "SHUDH371", name: "Shudh Kabuli Chickpeas 8x2Kg", cost: 1.23, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH372", name: "Shudh White Peas 8x2 kg", cost: 1.76, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH373", name: "Shudh Langar Dal 8x2kg", cost: 2.98, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH387", name: "Shudh Kabuli Chickpeas 4Kg", cost: 6.97, status: "Active", qtyPerCarton: 1, packGrams: 4000 },
  { id: "SHUDH397", name: "Shudh Punjabi Dal (Mix) 8x2kg", cost: 3.05, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH400", name: "Shudh Moong Masoor Dal Mix 4x4kg", cost: 8.44, status: "Active", qtyPerCarton: 4, packGrams: 4000 },
  { id: "SHUDH401", name: "Shudh Moong Celera 8x2kg", cost: 0, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH402", name: "Shudh Moong Celera 1x5kg", cost: 10.55, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH403", name: "Shudh Urad Gota 8x2kg", cost: 5.55, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH404", name: "Shudh Kabuli 8 x 2Kg", cost: 0, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH411", name: "Shudh White peas(Vatana) 15x1kg", cost: 0.93, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH484", name: "Shudh Red Peanut 14x1kg", cost: 5.10, status: "Active", qtyPerCarton: 14, packGrams: 1000 },
  { id: "SHUDH487", name: "Shudh Raw Peanut 15x1kg", cost: 4.20, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH510", name: "Shudh Cranberry beans 5kg", cost: 14.65, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH515", name: "Shudh Wheat 16 x 1kg", cost: 1.66, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH516", name: "Shudh Black Eye Beans 16x1kg", cost: 1.87, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH707", name: "Shudh Soya Bean 16x1Kg", cost: 1.46, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH710", name: "Shudh Blue peas 1x5kg", cost: 6.56, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH750", name: "Shudh Black Eye Beans 8x2kg", cost: 3.64, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH751", name: "Shudh Red Whole Lentils (Brown) - 8x2kg", cost: 2.42, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH752", name: "Shudh Red Whole Lentils (Brown) - 1x5kg", cost: 6.61, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH986", name: "Shudh Black Urad Dal 1x5kg", cost: 9.22, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH989", name: "Shudh Punjabi Dal (Mix) 15x1kg", cost: 1.72, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  { id: "SHUDH990", name: "Shudh Light Kidney Beans 16x1kg", cost: 2.83, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH991", name: "Shudh Light Kidney Beans(Dal) 8x2kg", cost: 5.97, status: "Active", qtyPerCarton: 8, packGrams: 2000 },
  { id: "SHUDH992", name: "Shudh Light Kidney Beans (Dal) 3x5kg", cost: 11.61, status: "Active", qtyPerCarton: 3, packGrams: 5000 },
  { id: "SHUDH994", name: "Shudh Kabuli Chikpeas (9MM) 1x5kg", cost: 8.10, status: "Active", qtyPerCarton: 1, packGrams: 5000 },
  { id: "SHUDH998", name: "Shudh Toor Dal 24x1kg", cost: 2.63, status: "Active", qtyPerCarton: 24, packGrams: 1000 },
  { id: "SHUDH999", name: "Shudh Dark Kidney Beans 15x1kg", cost: 2.41, status: "Active", qtyPerCarton: 15, packGrams: 1000 },
  // Spices / Dry goods (file 2)
  { id: "AACHI108", name: "Shudh Garam Masala Whole 25 x 250g", cost: 4.03, status: "Active", qtyPerCarton: 25, packGrams: 250 },
  { id: "CHAR12", name: "Charminar Phool Makhana 100gx16", cost: 2.13, status: "Active", qtyPerCarton: 16, packGrams: 100 },
  { id: "CHAR13", name: "Charminar Phool Makhana 200g x 7", cost: 5.02, status: "Active", qtyPerCarton: 7, packGrams: 200 },
  { id: "RAM029", name: "Shudh Garam Masala Whole 18 X 500g", cost: 7.21, status: "Active", qtyPerCarton: 18, packGrams: 500 },
  { id: "RAM123", name: "Shudh Bay Leaves 25x100gm", cost: 0.48, status: "Active", qtyPerCarton: 25, packGrams: 100 },
  { id: "SHUDH029", name: "Shudh Ajwain 10x 1kg", cost: 4.36, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH030", name: "Shudh Cumin whole 40x200g (jeera)", cost: 0.93, status: "Active", qtyPerCarton: 40, packGrams: 200 },
  { id: "SHUDH032", name: "Shudh Linseed (Alsi) 20x500gm", cost: 1.25, status: "Active", qtyPerCarton: 20, packGrams: 500 },
  { id: "SHUDH036", name: "Shudh Black Pepper Whole 30x 100g", cost: 0.50, status: "Active", qtyPerCarton: 30, packGrams: 100 },
  { id: "SHUDH037", name: "Shudh Black Pepper Whole 10x1Kg", cost: 2.84, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH039", name: "Shudh Black Pepper Whole 10x200g", cost: 2.79, status: "Active", qtyPerCarton: 10, packGrams: 200 },
  { id: "SHUDH053", name: "Shudh Ajwain 40 x 250gm", cost: 1.40, status: "Active", qtyPerCarton: 40, packGrams: 250 },
  { id: "SHUDH058", name: "Shudh Chilli Whole 20x250gm", cost: 1.09, status: "Active", qtyPerCarton: 20, packGrams: 250 },
  { id: "SHUDH077", name: "Shudh Cumin Whole 16x500g (Jeera)", cost: 2.08, status: "Active", qtyPerCarton: 16, packGrams: 500 },
  { id: "SHUDH08", name: "Shudh Raw Cashews 15x800g", cost: 0, status: "Active", qtyPerCarton: 15, packGrams: 800 },
  { id: "SHUDH081", name: "Shudh Cardamom Black 20x100g", cost: 3.77, status: "Active", qtyPerCarton: 20, packGrams: 100 },
  { id: "SHUDH082", name: "Shudh Cinnamon Bark 25x100g", cost: 0.51, status: "Active", qtyPerCarton: 25, packGrams: 100 },
  { id: "SHUDH083", name: "Shudh Cloves Whole 15x100g", cost: 1.76, status: "Active", qtyPerCarton: 15, packGrams: 100 },
  { id: "SHUDH1", name: "Shudh Charmagaz 20x400gm", cost: 4.30, status: "Active", qtyPerCarton: 20, packGrams: 400 },
  { id: "SHUDH104", name: "Shudh Kalounji 20x200g", cost: 1.13, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH117", name: "Shudh Mishri with Thread 20x200gm", cost: 1.92, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH120", name: "Shudh Mishri (CUBES) 20x200g", cost: 0.46, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH131", name: "Shudh Cardamom Green 25x100g", cost: 4.37, status: "Active", qtyPerCarton: 25, packGrams: 100 },
  { id: "SHUDH132", name: "Shudh Cardamom Green IND 25x50g", cost: 2.63, status: "Active", qtyPerCarton: 25, packGrams: 50 },
  { id: "SHUDH138", name: "Shudh Charmagaz 50x200gm", cost: 2.15, status: "Active", qtyPerCarton: 50, packGrams: 200 },
  { id: "SHUDH144", name: "Shudh Phool Makhana 6x500g", cost: 11.28, status: "Active", qtyPerCarton: 6, packGrams: 500 },
  { id: "SHUDH152", name: "Shudh Phool Makhana 20x100g", cost: 2.59, status: "Active", qtyPerCarton: 20, packGrams: 100 },
  { id: "SHUDH170", name: "Shudh Phool Makhana 5x400g", cost: 8.43, status: "Active", qtyPerCarton: 5, packGrams: 400 },
  { id: "SHUDH171", name: "Shudh Sultanas(kishmish) 25x400g", cost: 2.20, status: "Active", qtyPerCarton: 25, packGrams: 400 },
  { id: "SHUDH172", name: "Shudh Phool Makhana 10x200g", cost: 4.72, status: "Active", qtyPerCarton: 10, packGrams: 200 },
  { id: "SHUDH174", name: "Shudh Munakka 10x500g", cost: 8.35, status: "Active", qtyPerCarton: 10, packGrams: 500 },
  { id: "SHUDH179", name: "Shudh Kamar Khas 20x200gm", cost: 1.88, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH180", name: "Shudh Rai (20X200g)", cost: 0.45, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH199", name: "Shudh Green Cardamom 10 x 200g", cost: 10.63, status: "Active", qtyPerCarton: 10, packGrams: 200 },
  { id: "SHUDH200", name: "Shudh Cardamom Green 10x1Kg", cost: 49.07, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH216", name: "Shudh Fennel Seeds 20 x 250g", cost: 1.40, status: "Active", qtyPerCarton: 20, packGrams: 250 },
  { id: "SHUDH217", name: "Shudh Fennel Seeds 25 x 400g", cost: 1.45, status: "Active", qtyPerCarton: 25, packGrams: 400 },
  { id: "SHUDH218", name: "Shudh Fennel Seeds 20 x 500g", cost: 2.51, status: "Active", qtyPerCarton: 20, packGrams: 500 },
  { id: "SHUDH219", name: "Shudh Fennel Seeds 10x1Kg", cost: 4.81, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH236", name: "Shudh Coriander Whole 16x400g", cost: 1.85, status: "Active", qtyPerCarton: 16, packGrams: 400 },
  { id: "SHUDH242", name: "Shudh Sesame Seeds 12x1kg", cost: 3.75, status: "Active", qtyPerCarton: 12, packGrams: 1000 },
  { id: "SHUDH244", name: "Shudh Gond Katira 20x200g", cost: 1.73, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH246", name: "Shudh Kishmish Sultana 20x500g", cost: 4.55, status: "Active", qtyPerCarton: 20, packGrams: 500 },
  { id: "SHUDH253", name: "Shudh Linseed(Alsi Whole) 16 x 1Kg", cost: 2.44, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH271", name: "Shudh Black Pepper Whole 12x500g", cost: 2.11, status: "Active", qtyPerCarton: 12, packGrams: 500 },
  { id: "SHUDH281", name: "Shudh Gond Edible Gum 20x200gm", cost: 1.53, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH295", name: "Shudh Fenugreek 48x100g (kasuri methi)", cost: 1.39, status: "Active", qtyPerCarton: 48, packGrams: 100 },
  { id: "SHUDH296", name: "Shudh Fenugreek 6x1Kg (kasuri Methi)", cost: 9.77, status: "Active", qtyPerCarton: 6, packGrams: 1000 },
  { id: "SHUDH302", name: "Shudh Sultanas(Kishmish) 20x200gm", cost: 1.86, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH306", name: "Shudh Mulethi Whole 20x200g", cost: 1.18, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH315", name: "Shudh Munakka 20x200g", cost: 3.67, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH320", name: "Shudh Chilli Flakes 40x200g", cost: 1.27, status: "Active", qtyPerCarton: 40, packGrams: 200 },
  { id: "SHUDH321", name: "Shudh Chilli Flakes 40x400g", cost: 2.26, status: "Active", qtyPerCarton: 40, packGrams: 400 },
  { id: "SHUDH324", name: "Shudh Fennel Seeds 30 X 200g", cost: 0.98, status: "Active", qtyPerCarton: 30, packGrams: 200 },
  { id: "SHUDH325", name: "Shudh Fennel Seeds 10X 800g", cost: 3.12, status: "Active", qtyPerCarton: 10, packGrams: 800 },
  { id: "SHUDH326", name: "Shudh Imli Slab 10 x 1kg", cost: 2.72, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH327", name: "Shudh Imli Slab 50x200gm", cost: 0.60, status: "Active", qtyPerCarton: 50, packGrams: 200 },
  { id: "SHUDH328", name: "Shudh Imli Slab 20x500gm", cost: 1.42, status: "Active", qtyPerCarton: 20, packGrams: 500 },
  { id: "SHUDH337", name: "Shudh Black Mustard Seeds 30x400g", cost: 0.65, status: "Active", qtyPerCarton: 30, packGrams: 400 },
  { id: "SHUDH375", name: "Shudh Black Mustard seeds 20x500g", cost: 1.62, status: "Active", qtyPerCarton: 20, packGrams: 500 },
  { id: "SHUDH388", name: "Shudh Citric Acid 20X150g", cost: 0.37, status: "Active", qtyPerCarton: 20, packGrams: 150 },
  { id: "SHUDH391", name: "Shudh Cinnamon Quills 15x100g", cost: 0.87, status: "Active", qtyPerCarton: 15, packGrams: 100 },
  { id: "SHUDH422", name: "Shudh Raw Cashews 15x400g", cost: 5.13, status: "Active", qtyPerCarton: 15, packGrams: 400 },
  { id: "SHUDH425", name: "Shudh Raw Almonds 15x400g", cost: 5.00, status: "Active", qtyPerCarton: 15, packGrams: 400 },
  { id: "SHUDH427", name: "Shudh Chilli Whole 25x50g", cost: 0.42, status: "Active", qtyPerCarton: 25, packGrams: 50 },
  { id: "SHUDH451", name: "Shudh Chilli Whole 10x1kg", cost: 8.35, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH511", name: "Shudh Coriander Whole 25x200g", cost: 0.86, status: "Active", qtyPerCarton: 25, packGrams: 200 },
  { id: "SHUDH513", name: "Shudh Chilli Whole 20x200g", cost: 1.55, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH517", name: "Shudh Fenugreek Seeds 16x1kg (Methi dana)", cost: 1.51, status: "Active", qtyPerCarton: 16, packGrams: 1000 },
  { id: "SHUDH518", name: "Shudh Fenugreek Seeds 20x400g (Methi Dana)", cost: 0.61, status: "Active", qtyPerCarton: 20, packGrams: 400 },
  { id: "SHUDH521", name: "Shudh Coriander Whole 750g", cost: 1.61, status: "Active", qtyPerCarton: 1, packGrams: 750 },
  { id: "SHUDH565", name: "Shudh Edible Fatkari White 20x100g", cost: 0.21, status: "Active", qtyPerCarton: 20, packGrams: 100 },
  { id: "SHUDH583", name: "Shudh Charmagaz 10x800g", cost: 12.79, status: "Active", qtyPerCarton: 10, packGrams: 800 },
  { id: "SHUDH585", name: "Shudh Black Kalijeeri 20x100g", cost: 1.63, status: "Active", qtyPerCarton: 20, packGrams: 100 },
  { id: "SHUDH590", name: "Shudh Cumin Whole 10x1kg (Jeera)", cost: 4.08, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH591", name: "Shudh Cumin Whole 12x800g (Jeera)", cost: 3.15, status: "Active", qtyPerCarton: 12, packGrams: 800 },
  { id: "SHUDH592", name: "Shudh Cumin Whole 20x400g (Jeera)", cost: 1.59, status: "Active", qtyPerCarton: 20, packGrams: 400 },
  { id: "SHUDH596", name: "Shudh Garam Masala 20 X 500g", cost: 2.94, status: "Active", qtyPerCarton: 20, packGrams: 500 },
  { id: "SHUDH599", name: "Shudh Black Mustard Seeds 20X200g", cost: 0.56, status: "Active", qtyPerCarton: 20, packGrams: 200 },
  { id: "SHUDH603", name: "Shudh Yellow Mustard Seeds 25x 400g", cost: 1.05, status: "Active", qtyPerCarton: 25, packGrams: 400 },
  { id: "SHUDH609", name: "Shudh Black Mustard Seeds 10 x 1Kg", cost: 2.76, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH701", name: "GARAM MASALA 25X200g", cost: 0.95, status: "Active", qtyPerCarton: 25, packGrams: 200 },
  { id: "SHUDH771", name: "Shudh Coriander Whole 40x250g", cost: 1.25, status: "Active", qtyPerCarton: 40, packGrams: 250 },
  { id: "SHUDH802", name: "Shudh Cloves Whole 20x50g", cost: 0.83, status: "Active", qtyPerCarton: 20, packGrams: 50 },
  { id: "SHUDH808", name: "Shudh Ajwain 25x 400g", cost: 1.45, status: "Active", qtyPerCarton: 25, packGrams: 400 },
  { id: "SHUDH810", name: "Shudh Ginger Whole 30x200g", cost: 1.43, status: "Active", qtyPerCarton: 30, packGrams: 200 },
  { id: "SHUDH833", name: "Shudh Sultanas(kishmish) 10x1kg", cost: 5.50, status: "Active", qtyPerCarton: 10, packGrams: 1000 },
  { id: "SHUDH848", name: "Shudh Sultana Green (Kishmish) 15 x 800g", cost: 0, status: "Active", qtyPerCarton: 15, packGrams: 800 },
  { id: "SHUDH870", name: "Shudh Coriander Whole 20x500g", cost: 1.71, status: "Active", qtyPerCarton: 20, packGrams: 500 },
  { id: "SHUDH973", name: "Shudh Star Aniseed 15x100g", cost: 1.37, status: "Active", qtyPerCarton: 15, packGrams: 100 },
  { id: "SHUDH974", name: "Shudh Black pepper Whole 15x400g", cost: 5.21, status: "Active", qtyPerCarton: 15, packGrams: 400 },
  { id: "SHUHD241", name: "Shudh Sesame Seeds 20x400g", cost: 1.28, status: "Active", qtyPerCarton: 20, packGrams: 400 },
];

function today() { return new Date().toISOString().split("T")[0]; }
function formatDate(d) {
  if (!d) return "";
  const [y, m, day] = d.split("-");
  return `${day}/${m}/${y}`;
}
function fmtG(g) { return g >= 1000 ? `${g/1000}kg` : `${g}g`; }

const emptyForm = () => ({
  id: Date.now() + Math.random(),
  date: today(),
  bulkItemId: "",
  packedItemId: "",
  bulkBagsUsed: "",
  packedPieces: "",
  cartonsProduced: "",
  unitCostBulk: "",
  note: "",
});

export default function ProductionPortal() {
  const [records, setRecords] = useState([]);
  const [form, setForm] = useState(emptyForm());
  const [tab, setTab] = useState("add");
  const [toast, setToast] = useState("");
  const [packedSearch, setPackedSearch] = useState("");
  const [showPackedDropdown, setShowPackedDropdown] = useState(false);
  const [bulkSearch, setBulkSearch] = useState("");
  const [showBulkDropdown, setShowBulkDropdown] = useState(false);
  const [filterDate, setFilterDate] = useState("");
  const [recSearch, setRecSearch] = useState("");

  const showToast = (msg) => { setToast(msg); setTimeout(() => setToast(""), 3200); };

  const bulkItem = BULK_ITEMS.find(b => b.id === form.bulkItemId);
  const packedItem = PACKED_ITEMS.find(p => p.id === form.packedItemId);

  const filteredBulk = BULK_ITEMS.filter(b =>
    b.name.toLowerCase().includes(bulkSearch.toLowerCase()) ||
    b.id.toLowerCase().includes(bulkSearch.toLowerCase())
  ).slice(0, 8);

  const filteredPacked = PACKED_ITEMS.filter(p =>
    (p.name.toLowerCase().includes(packedSearch.toLowerCase()) ||
     p.id.toLowerCase().includes(packedSearch.toLowerCase())) &&
    p.status === "Active"
  ).slice(0, 10);

  const selectBulk = (item) => {
    setForm(f => ({ ...f, bulkItemId: item.id }));
    setBulkSearch(item.name);
    setShowBulkDropdown(false);
  };

  const selectPacked = (item) => {
    setForm(f => ({ ...f, packedItemId: item.id }));
    setPackedSearch(`${item.id} – ${item.name}`);
    setShowPackedDropdown(false);
    // Auto-calc pieces and cartons if bulkBagsUsed is set
    setTimeout(() => autoCalc(form.bulkBagsUsed, item), 50);
  };

  const autoCalc = (bags, pItem) => {
    const b = pItem || packedItem;
    const blk = bulkItem;
    if (!b || !blk || !bags) return;
    const totalG = parseFloat(bags) * blk.bulkKg * 1000;
    const pieces = Math.floor(totalG / b.packGrams);
    const cartons = b.qtyPerCarton ? Math.floor(pieces / b.qtyPerCarton) : 0;
    setForm(f => ({ ...f, packedPieces: String(pieces), cartonsProduced: String(cartons) }));
  };

  const handleBagsChange = (val) => {
    setForm(f => ({ ...f, bulkBagsUsed: val }));
    autoCalc(val, null);
  };

  const handleSubmit = () => {
    if (!form.bulkItemId) return showToast("⚠️ Select a bulk item");
    if (!form.packedItemId) return showToast("⚠️ Select a packed item");
    if (!form.packedPieces) return showToast("⚠️ Enter pieces packed");
    const totalKgPacked = (parseFloat(form.packedPieces) * packedItem.packGrams) / 1000;
    setRecords(r => [...r, {
      ...form,
      bulkItem, packedItem,
      totalKgPacked,
      totalKgBulk: parseFloat(form.bulkBagsUsed || 0) * (bulkItem?.bulkKg || 0),
      submittedAt: new Date().toLocaleString("en-AU"),
    }]);
    setForm(emptyForm());
    setBulkSearch(""); setPackedSearch("");
    showToast("✅ Production record saved!");
    setTab("records");
  };

  const downloadExcel = () => {
    if (!records.length) return showToast("No records to export");
    const rows = [];
    records.forEach(rec => {
      const bags = parseFloat(rec.bulkBagsUsed) || 0;
      const bulkCost = parseFloat(rec.unitCostBulk) || rec.bulkItem?.cost || 0;
      const pieces = parseFloat(rec.packedPieces) || 0;
      const packedUnitCost = pieces > 0 ? parseFloat(((bags * bulkCost) / pieces).toFixed(4)) : 0;
      rows.push({
        Branch: BRANCH, "Inventory ID": rec.bulkItemId, Warehouse: WAREHOUSE,
        Location: LOCATION, Description: rec.bulkItem?.name || "",
        Quantity: -bags, UOM: "PCS", "Unit Cost": bulkCost,
        "Ext. Cost": parseFloat((-bags * bulkCost).toFixed(2)),
        "Lot/Serial Nbr.": "", "Expiration Date": "", "Receipt Nbr.": "", "Reason Code": REASON_CODE,
      });
      rows.push({
        Branch: BRANCH, "Inventory ID": rec.packedItemId, Warehouse: WAREHOUSE,
        Location: LOCATION, Description: rec.packedItem?.name || "",
        Quantity: pieces, UOM: "PCS", "Unit Cost": packedUnitCost,
        "Ext. Cost": parseFloat((pieces * packedUnitCost).toFixed(2)),
        "Lot/Serial Nbr.": "", "Expiration Date": "", "Receipt Nbr.": "", "Reason Code": REASON_CODE,
      });
    });
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [12,14,10,8,40,10,6,10,12,14,16,14,14].map(w => ({ wch: w }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Adjustments");
    XLSX.writeFile(wb, `Production_Adjustments_${new Date().toISOString().slice(0,10).replace(/-/g,"")}.xlsx`);
    showToast("✅ Excel downloaded! Import into MYOB.");
  };

  const filteredRecords = records.filter(r => {
    const mD = !filterDate || r.date === filterDate;
    const mS = !recSearch || r.bulkItem?.name?.toLowerCase().includes(recSearch.toLowerCase()) ||
      r.packedItem?.name?.toLowerCase().includes(recSearch.toLowerCase());
    return mD && mS;
  });

  const todayKg = records.filter(r => r.date === today()).reduce((s, r) => s + (r.totalKgPacked || 0), 0);

  const inp = { width: "100%", boxSizing: "border-box", border: "1px solid #d1d5db", borderRadius: 8, padding: "9px 12px", fontSize: 14, outline: "none", fontFamily: "inherit" };
  const lbl = { display: "block", fontSize: 12, fontWeight: 600, color: "#374151", marginBottom: 5 };

  return (
    <div style={{ fontFamily: "'Segoe UI', Arial, sans-serif", background: "#f0f4f8", minHeight: "100vh" }}>
      {/* Header */}
      <div style={{ background: "linear-gradient(135deg, #1a3c5e 0%, #2563a8 100%)", color: "#fff", padding: "18px 24px 0" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 14, marginBottom: 4 }}>
          <img src="data:image/png;base64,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" alt="Shudh Logo" style={{ height: 52, background: "#fff", borderRadius: 8, padding: "4px 8px" }} />
          <div>
            <div style={{ fontWeight: 700, fontSize: 18, letterSpacing: 0.3 }}>Production Portal</div>
            <div style={{ fontSize: 12, opacity: 0.8 }}>Bulk → Packed Recording · MYOB Adjustments</div>
          </div>
          <div style={{ marginLeft: "auto", textAlign: "right" }}>
            <div style={{ fontSize: 11, opacity: 0.75 }}>Today's Output</div>
            <div style={{ fontSize: 22, fontWeight: 700 }}>{todayKg.toFixed(1)} kg</div>
          </div>
        </div>
        <div style={{ display: "flex", gap: 4, marginTop: 8 }}>
          {["add", "records"].map(t => (
            <button key={t} onClick={() => setTab(t)} style={{
              background: tab === t ? "#fff" : "transparent", color: tab === t ? "#1a3c5e" : "#fff",
              border: "none", borderRadius: "8px 8px 0 0", padding: "8px 22px",
              fontWeight: 600, fontSize: 14, cursor: "pointer",
            }}>
              {t === "add" ? "➕ Add Production" : `📋 Records (${records.length})`}
            </button>
          ))}
        </div>
      </div>

      {toast && (
        <div style={{ position: "fixed", top: 16, right: 16, zIndex: 999, background: toast.startsWith("✅") ? "#16a34a" : "#dc2626", color: "#fff", borderRadius: 10, padding: "12px 20px", fontWeight: 600, fontSize: 14, boxShadow: "0 4px 16px rgba(0,0,0,0.2)" }}>
          {toast}
        </div>
      )}

      <div style={{ maxWidth: 860, margin: "0 auto", padding: "0 16px 40px" }}>
        {tab === "add" && (
          <div style={{ background: "#fff", borderRadius: "0 12px 12px 12px", boxShadow: "0 2px 12px rgba(0,0,0,0.08)", padding: 24 }}>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>

              {/* Date */}
              <div>
                <label style={lbl}>📅 Production Date</label>
                <input type="date" value={form.date} onChange={e => setForm(f => ({ ...f, date: e.target.value }))} style={inp} />
              </div>

              {/* Bulk item search */}
              <div style={{ position: "relative" }}>
                <label style={lbl}>📦 Bulk Item Used</label>
                <input
                  type="text" placeholder="Search bulk product or ID..."
                  value={bulkSearch}
                  onChange={e => { setBulkSearch(e.target.value); setShowBulkDropdown(true); setForm(f => ({ ...f, bulkItemId: "" })); }}
                  onFocus={() => setShowBulkDropdown(true)}
                  style={inp}
                />
                {showBulkDropdown && bulkSearch && filteredBulk.length > 0 && (
                  <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: "#fff", border: "1px solid #d1d5db", borderRadius: 8, zIndex: 100, boxShadow: "0 4px 12px rgba(0,0,0,0.12)", maxHeight: 240, overflowY: "auto" }}>
                    {filteredBulk.map(b => (
                      <div key={b.id} onClick={() => selectBulk(b)}
                        style={{ padding: "9px 12px", cursor: "pointer", borderBottom: "1px solid #f3f4f6", fontSize: 13 }}
                        onMouseEnter={e => e.currentTarget.style.background = "#eff6ff"}
                        onMouseLeave={e => e.currentTarget.style.background = ""}
                      >
                        <span style={{ fontWeight: 600, color: "#1a3c5e" }}>{b.id}</span> — {b.name}
                        <span style={{ float: "right", color: "#6b7280", fontSize: 11 }}>{b.bulkKg}kg</span>
                      </div>
                    ))}
                  </div>
                )}
                {bulkItem && (
                  <div style={{ fontSize: 11, color: "#16a34a", marginTop: 3, fontWeight: 600 }}>
                    ✓ {bulkItem.id} · {bulkItem.bulkKg}kg per bag
                  </div>
                )}
              </div>

              {/* Bags used */}
              <div>
                <label style={lbl}>
                  🎒 Bags / Boxes Used
                  {bulkItem && <span style={{ color: "#2563a8", fontWeight: 600 }}> (each {bulkItem.bulkKg}kg)</span>}
                </label>
                <input type="number" min="0" placeholder="e.g. 24"
                  value={form.bulkBagsUsed} onChange={e => handleBagsChange(e.target.value)} style={inp} />
                {bulkItem && form.bulkBagsUsed && (
                  <div style={{ fontSize: 11, color: "#6b7280", marginTop: 3 }}>
                    = <b>{(parseFloat(form.bulkBagsUsed) * bulkItem.bulkKg).toFixed(0)} kg</b> total bulk input
                  </div>
                )}
              </div>

              {/* Bulk unit cost */}
              <div>
                <label style={lbl}>💲 Bulk Cost per Bag ($)</label>
                <input type="number" min="0" step="0.01" placeholder="e.g. 87.23"
                  value={form.unitCostBulk} onChange={e => setForm(f => ({ ...f, unitCostBulk: e.target.value }))} style={inp} />
              </div>

              {/* Packed item search - full width */}
              <div style={{ gridColumn: "1/-1", position: "relative" }}>
                <label style={lbl}>📦 Packed Item (search by name or inventory ID)</label>
                <input
                  type="text" placeholder="e.g. Fenugreek Seeds 16x1kg or SHUDH517..."
                  value={packedSearch}
                  onChange={e => { setPackedSearch(e.target.value); setShowPackedDropdown(true); setForm(f => ({ ...f, packedItemId: "" })); }}
                  onFocus={() => setShowPackedDropdown(true)}
                  style={{ ...inp, background: packedItem ? "#f0fdf4" : undefined }}
                />
                {showPackedDropdown && packedSearch && filteredPacked.length > 0 && (
                  <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: "#fff", border: "1px solid #d1d5db", borderRadius: 8, zIndex: 100, boxShadow: "0 4px 12px rgba(0,0,0,0.12)", maxHeight: 280, overflowY: "auto" }}>
                    {filteredPacked.map(p => (
                      <div key={p.id} onClick={() => selectPacked(p)}
                        style={{ padding: "9px 14px", cursor: "pointer", borderBottom: "1px solid #f3f4f6", fontSize: 13 }}
                        onMouseEnter={e => e.currentTarget.style.background = "#eff6ff"}
                        onMouseLeave={e => e.currentTarget.style.background = ""}
                      >
                        <span style={{ fontWeight: 700, color: "#1a3c5e", marginRight: 8 }}>{p.id}</span>
                        {p.name}
                        <span style={{ float: "right", color: "#6b7280", fontSize: 11 }}>
                          {fmtG(p.packGrams)} · {p.qtyPerCarton}/ctn
                        </span>
                      </div>
                    ))}
                  </div>
                )}
                {packedItem && (
                  <div style={{ fontSize: 11, color: "#16a34a", marginTop: 3, fontWeight: 600 }}>
                    ✓ Pack size: {fmtG(packedItem.packGrams)} · {packedItem.qtyPerCarton} pcs/carton · Last cost: ${packedItem.cost}
                  </div>
                )}
              </div>

              {/* Pieces */}
              <div>
                <label style={lbl}>🔢 Total Pieces Packed</label>
                <input type="number" min="0" placeholder="Auto-calculated"
                  value={form.packedPieces} onChange={e => setForm(f => ({ ...f, packedPieces: e.target.value }))} style={{ ...inp, background: form.packedPieces ? "#f0fdf4" : undefined }} />
                <button onClick={() => autoCalc(form.bulkBagsUsed, null)}
                  style={{ marginTop: 4, background: "#eff6ff", border: "1px solid #bfdbfe", borderRadius: 6, padding: "4px 10px", fontSize: 12, cursor: "pointer", color: "#1e40af" }}>
                  🔄 Recalculate
                </button>
              </div>

              {/* Cartons */}
              <div>
                <label style={lbl}>🗃️ Cartons Produced</label>
                <input type="number" min="0" placeholder="Auto-calculated"
                  value={form.cartonsProduced} onChange={e => setForm(f => ({ ...f, cartonsProduced: e.target.value }))} style={{ ...inp, background: form.cartonsProduced ? "#f0fdf4" : undefined }} />
              </div>

              {/* Note */}
              <div style={{ gridColumn: "1/-1" }}>
                <label style={lbl}>📌 Notes (optional)</label>
                <input type="text" placeholder="Any notes for this run..."
                  value={form.note} onChange={e => setForm(f => ({ ...f, note: e.target.value }))} style={inp} />
              </div>
            </div>

            {/* Summary preview */}
            {bulkItem && packedItem && form.packedPieces && (
              <div style={{ background: "#eff6ff", border: "1px solid #bfdbfe", borderRadius: 10, padding: "14px 16px", marginTop: 16 }}>
                <div style={{ fontWeight: 700, color: "#1e40af", marginBottom: 8, fontSize: 13 }}>📊 Production Run Summary</div>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 10, fontSize: 13 }}>
                  <div><span style={{ color: "#6b7280" }}>Bulk in:</span><br /><b>{form.bulkBagsUsed} bags × {bulkItem.bulkKg}kg = {(parseFloat(form.bulkBagsUsed||0)*bulkItem.bulkKg).toFixed(0)}kg</b></div>
                  <div><span style={{ color: "#6b7280" }}>Pack size:</span><br /><b>{fmtG(packedItem.packGrams)} per unit</b></div>
                  <div><span style={{ color: "#6b7280" }}>Pieces out:</span><br /><b>{form.packedPieces} pcs</b></div>
                  <div><span style={{ color: "#6b7280" }}>Cartons:</span><br /><b>{form.cartonsProduced || "—"} ctns ({packedItem.qtyPerCarton} pcs each)</b></div>
                  <div><span style={{ color: "#6b7280" }}>Total packed:</span><br /><b>{((parseFloat(form.packedPieces)||0)*packedItem.packGrams/1000).toFixed(2)} kg</b></div>
                  <div><span style={{ color: "#6b7280" }}>MYOB rows:</span><br /><b>−{form.bulkBagsUsed} {bulkItem.id} / +{form.packedPieces} {packedItem.id}</b></div>
                </div>
              </div>
            )}

            <div style={{ marginTop: 20, display: "flex", gap: 12 }}>
              <button onClick={handleSubmit} style={{ background: "linear-gradient(135deg, #1a3c5e, #2563a8)", color: "#fff", border: "none", borderRadius: 10, padding: "12px 28px", fontWeight: 700, fontSize: 15, cursor: "pointer", flex: 1 }}>
                ✅ Save Production Record
              </button>
              <button onClick={() => { setForm(emptyForm()); setBulkSearch(""); setPackedSearch(""); }}
                style={{ background: "#f3f4f6", color: "#374151", border: "1px solid #d1d5db", borderRadius: 10, padding: "12px 18px", fontWeight: 600, cursor: "pointer" }}>
                🔄 Reset
              </button>
            </div>
          </div>
        )}

        {tab === "records" && (
          <div style={{ background: "#fff", borderRadius: "0 12px 12px 12px", boxShadow: "0 2px 12px rgba(0,0,0,0.08)", padding: 24 }}>
            <div style={{ display: "flex", gap: 10, marginBottom: 16, flexWrap: "wrap", alignItems: "center" }}>
              <input type="text" placeholder="🔍 Search product..." value={recSearch} onChange={e => setRecSearch(e.target.value)}
                style={{ border: "1px solid #d1d5db", borderRadius: 8, padding: "8px 12px", fontSize: 14, width: 200, outline: "none" }} />
              <input type="date" value={filterDate} onChange={e => setFilterDate(e.target.value)}
                style={{ border: "1px solid #d1d5db", borderRadius: 8, padding: "8px 12px", fontSize: 14, outline: "none" }} />
              {filterDate && <button onClick={() => setFilterDate("")} style={{ background: "#f3f4f6", border: "1px solid #d1d5db", borderRadius: 6, padding: "6px 10px", cursor: "pointer", fontSize: 12 }}>✕ Clear</button>}
              <div style={{ marginLeft: "auto" }}>
                <button onClick={downloadExcel} style={{ background: "#16a34a", color: "#fff", border: "none", borderRadius: 10, padding: "10px 18px", fontWeight: 700, fontSize: 14, cursor: "pointer" }}>
                  ⬇️ Download MYOB Excel ({records.length} runs)
                </button>
              </div>
            </div>

            {filteredRecords.length === 0 ? (
              <div style={{ textAlign: "center", padding: "48px 0", color: "#9ca3af" }}>
                <div style={{ fontSize: 52, marginBottom: 8 }}>📭</div>
                <div style={{ fontWeight: 600 }}>{records.length === 0 ? "No records yet — add your first run!" : "No records match filter."}</div>
              </div>
            ) : (
              <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                  <thead>
                    <tr style={{ background: "#1a3c5e", color: "#fff" }}>
                      {["Date","Bulk Item","Bags","→ Packed Item","Pack Size","Pieces","Cartons","kg Out",""].map(h => (
                        <th key={h} style={{ padding: "10px 10px", textAlign: "left", fontWeight: 600, whiteSpace: "nowrap" }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRecords.map((r, i) => (
                      <tr key={r.id} style={{ background: i % 2 === 0 ? "#f8fafc" : "#fff", borderBottom: "1px solid #e5e7eb" }}>
                        <td style={{ padding: "9px 10px" }}>{formatDate(r.date)}</td>
                        <td style={{ padding: "9px 10px" }}>
                          <div style={{ fontWeight: 600, fontSize: 12, color: "#1a3c5e" }}>{r.bulkItemId}</div>
                          <div style={{ fontSize: 11, color: "#6b7280", maxWidth: 140 }}>{r.bulkItem?.name}</div>
                        </td>
                        <td style={{ padding: "9px 10px", fontWeight: 700 }}>{r.bulkBagsUsed}</td>
                        <td style={{ padding: "9px 10px" }}>
                          <div style={{ fontWeight: 600, fontSize: 12, color: "#1a3c5e" }}>{r.packedItemId}</div>
                          <div style={{ fontSize: 11, color: "#6b7280", maxWidth: 160 }}>{r.packedItem?.name}</div>
                        </td>
                        <td style={{ padding: "9px 10px" }}>
                          <span style={{ background: "#dbeafe", color: "#1e40af", borderRadius: 6, padding: "2px 7px", fontWeight: 600, fontSize: 12 }}>
                            {r.packedItem ? fmtG(r.packedItem.packGrams) : "—"}
                          </span>
                        </td>
                        <td style={{ padding: "9px 10px", fontWeight: 700 }}>{r.packedPieces}</td>
                        <td style={{ padding: "9px 10px" }}>{r.cartonsProduced || "—"}</td>
                        <td style={{ padding: "9px 10px", fontWeight: 600 }}>{r.totalKgPacked?.toFixed(1)}</td>
                        <td style={{ padding: "9px 10px" }}>
                          <button onClick={() => setRecords(rec => rec.filter(x => x.id !== r.id))}
                            style={{ background: "none", border: "1px solid #fee2e2", color: "#dc2626", borderRadius: 6, padding: "3px 8px", cursor: "pointer", fontSize: 12 }}>🗑️</button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr style={{ background: "#1a3c5e", color: "#fff", fontWeight: 700 }}>
                      <td colSpan={7} style={{ padding: "9px 10px" }}>TOTALS — {filteredRecords.length} run{filteredRecords.length !== 1 ? "s" : ""}</td>
                      <td style={{ padding: "9px 10px" }}>{filteredRecords.reduce((s, r) => s + (r.totalKgPacked || 0), 0).toFixed(1)} kg</td>
                      <td></td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            )}

            {records.length > 0 && (
              <div style={{ marginTop: 14, padding: 14, background: "#f0fdf4", borderRadius: 10, border: "1px solid #bbf7d0", fontSize: 13 }}>
                <b>💡 MYOB Import:</b> Download → MYOB → Inventory → Adjustments → Import. Each run = 2 rows (bulk decreases, packed increases).
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
