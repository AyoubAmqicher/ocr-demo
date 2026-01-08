
export interface EyeCorrection {
  sph: string | null;
  cyl: string | null;
  axis: number | null;
  add: string | null;
  prism: string | null;
}

export interface Measurements {
  mounting_height_mm: number | null;
  pupillary_distance_mm: number | null;
}

export interface OrderInfo {
  patient_name: string | null;
  lens_type: string | null;
  material: string | null;
  tint_coating: string | null;
  comments: string | null;
}

export interface PrescriptionResult {
  order_info: OrderInfo;
  measurements: Measurements;
  correction: {
    OD: EyeCorrection;
    OG: EyeCorrection;
  };
}

export interface AppState {
  image: string | null;
  clientMessage: string;
  result: PrescriptionResult | null;
  isLoading: boolean;
  error: string | null;
}
