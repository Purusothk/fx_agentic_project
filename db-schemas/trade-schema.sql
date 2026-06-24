
CREATE TABLE trades (
    trade_id UUID PRIMARY KEY,
    client_name VARCHAR(255),
    amount DECIMAL,
    currency_pair VARCHAR(20),
    status VARCHAR(50)
);
