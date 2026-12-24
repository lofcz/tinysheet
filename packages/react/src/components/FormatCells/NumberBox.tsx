import React, { useState } from "react";

type Props = {
  id: string;
  value: number;
  min: number;
  max: number;
  integer?: boolean;
  disabled?: boolean;
  list?: string;
  onChange: (value: number) => void;
};

/** A number that can be cleared and retyped; the last valid one counts. */
const NumberBox: React.FC<Props> = ({
  value,
  min,
  max,
  integer,
  onChange,
  ...rest
}) => {
  const [text, setText] = useState<string | null>(null);
  return (
    <input
      type="number"
      min={min}
      max={max}
      step={integer ? 1 : "any"}
      value={text ?? value}
      onChange={(e) => {
        const typed = e.target.value;
        setText(typed);
        const n = parseFloat(typed);
        if (Number.isNaN(n)) return;
        onChange(Math.max(min, Math.min(max, integer ? Math.round(n) : n)));
      }}
      onBlur={() => setText(null)}
      {...rest}
    />
  );
};

export default NumberBox;
