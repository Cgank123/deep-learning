# PyTorch 基础操作总结

> 依据官方 [Learn the Basics](https://docs.pytorch.org/tutorials/beginner/basics/intro.html)（PyTorch 2.16）整理。  
> 覆盖完整链路：**张量 → 数据加载 → 预处理 → 模型 → 自动求导 → 训练/评估 → 保存加载**。同一节内示例按顺序衔接。

## 0. 全流程地图

```text
原始数据
  └─ Dataset（单样本 + 标签）
       └─ Transform（预处理）
            └─ DataLoader（批处理 / 打乱）
                 └─ nn.Module（前向计算）
                      └─ Loss（误差）
                           └─ backward()（反向传播求梯度）
                                └─ optimizer.step()（更新参数）
                                     └─ eval() + no_grad()（评估/推理）
                                          └─ state_dict + torch.save / torch.load
```

| 环节 | 核心 API | 作用 |
|---|---|---|
| 张量 | `torch.tensor`、`Tensor` | 数值计算与自动求导 |
| 数据 | `Dataset`、`DataLoader` | 读取单样本、组织 mini-batch |
| 变换 | `torchvision.transforms.v2` | 图像/标签预处理 |
| 模型 | `torch.nn.Module`、`nn` | 搭建网络层 |
| 求导 | `torch.autograd` | 自动计算梯度 |
| 优化 | `torch.optim`、损失函数 | 更新模型参数 |
| 存取 | `state_dict`、`torch.save/load` | 持久化与复用模型 |

---

## 1. Tensor 张量

> 官方章节：[Tensors](https://docs.pytorch.org/tutorials/beginner/basics/tensorqs_tutorial.html)

### 1.1 创建张量

**知识点**

- Tensor 类似 NumPy `ndarray`，但支持 GPU/加速器与自动求导。
- `torch.tensor(data)`：从数据创建，自动推断 `dtype`。
- `torch.from_numpy(array)`：从 NumPy 数组创建。
- `torch.ones_like(x)`、`torch.rand_like(x)`：沿用 `x` 的形状、`dtype`、设备，也可显式覆盖属性。
- `torch.rand / ones / zeros(shape)`：按指定形状生成随机、全 1、全 0 张量。

**例程**

```python
import numpy as np
import torch

data = [[1, 2], [3, 4]]

x_data = torch.tensor(data)                         # 从列表创建，dtype=int64
np_array = np.array(data)
x_np = torch.from_numpy(np_array)                   # 从 NumPy 创建

x_ones = torch.ones_like(x_data)                    # 形状/dtype 同 x_data
x_rand = torch.rand_like(x_data, dtype=torch.float) # 覆盖 dtype

shape = (2, 3)
rand_tensor = torch.rand(shape)
ones_tensor = torch.ones(shape)
zeros_tensor = torch.zeros(shape)
```

### 1.2 属性与设备

**知识点**

- `tensor.shape`：形状；`tensor.dtype`：数据类型；`tensor.device`：所在设备。
- 张量默认创建在 CPU；用 `.to(device)` 迁移到加速器。
- 大张量跨设备复制耗时且占用额外内存，应尽量在目标设备上直接创建。

**例程**

```python
import torch

tensor = torch.rand(3, 4)
print(tensor.shape, tensor.dtype, tensor.device)

device = (
    torch.accelerator.current_accelerator().type
    if torch.accelerator.is_available()
    else "cpu"
)
tensor = tensor.to(device)
print(tensor.device)
```

### 1.3 索引与切片

**知识点**

- 支持 NumPy 风格索引：`t[0]` 取行，`t[:, 0]` 取列，`t[..., -1]` 取最后一列。
- 支持切片赋值，如 `t[:, 1] = 0`。
- 切片通常返回视图，修改视图会影响原张量；需要独立副本时用 `.clone()`。

**例程**

```python
import torch

tensor = torch.ones(4, 4)
print(tensor[0])        # 第 1 行
print(tensor[:, 0])     # 第 1 列
print(tensor[..., -1])  # 最后一列

tensor[:, 1] = 0        # 第 2 列置零
print(tensor)
```

### 1.4 拼接张量

**知识点**

- `torch.cat([a, b], dim=d)`：沿**已有维度** `d` 拼接，不增加维度。
- `torch.stack([a, b], dim=d)`：在指定位置**新增一个维度**后堆叠。
- 区分：`cat` 增加长度，`stack` 增加秩。

**例程**

```python
import torch

a = torch.ones(2, 3)
b = torch.zeros(2, 3)

print(torch.cat([a, b], dim=0).shape)    # (4, 3)
print(torch.cat([a, b], dim=1).shape)    # (2, 6)
print(torch.stack([a, b], dim=0).shape)  # (2, 2, 3)
```

### 1.5 算术运算

**知识点**

- `@` 或 `matmul`：矩阵乘法。
- `*` 或 `mul`：逐元素乘法，要求可广播。
- `out=`：把结果写入预先分配的张量，避免额外分配。
- `tensor.T`：二维张量的转置。

**例程**

```python
import torch

tensor = torch.ones(4, 4)

# 矩阵乘法
y1 = tensor @ tensor.T
y2 = tensor.matmul(tensor.T)
y3 = torch.empty_like(y1)
torch.matmul(tensor, tensor.T, out=y3)

# 逐元素乘法
z1 = tensor * tensor
z2 = tensor.mul(tensor)
z3 = torch.empty_like(tensor)
torch.mul(tensor, tensor, out=z3)
```

### 1.6 聚合与 `item()`

**知识点**

- `.sum()`、`.mean()` 等聚合操作返回张量，而不是 Python 数字。
- `.item()` 把**单元素张量**转成 Python 标量。
- 多元素张量不能直接调用 `.item()`。

**例程**

```python
import torch

tensor = torch.tensor([[1.0, 2.0], [3.0, 4.0]])
total = tensor.sum()
print(total, total.item(), type(total.item()))  # tensor(10.) 10.0 <class 'float'>
```

### 1.7 原地操作（In-place）

**知识点**

- 名称带下划线 `_` 的操作是原地操作：`add_`、`mul_`、`copy_`、`t_` 等。
- 直接修改原张量，节省内存。
- 在自动求导中会丢失计算历史，可能导致求导出错；训练代码中应谨慎使用。

**例程**

```python
import torch

tensor = torch.ones(2, 2)
tensor.add_(5)           # 原地加 5
print(tensor)

tensor.copy_(torch.zeros(2, 2))
print(tensor)
```

### 1.8 与 NumPy 互转

**知识点**

- CPU 张量与 NumPy 数组可以共享底层内存。
- 修改一方，另一方随之变化；`.numpy()` 与 `torch.from_numpy()` 都不复制数据。
- 需要切断联系时使用：Tensor 侧 `.clone()`，NumPy 侧 `.copy()`。

**例程**

```python
import numpy as np
import torch

# Tensor -> NumPy：共享内存
t = torch.ones(5)
n = t.numpy()
t.add_(1)
print(n)  # [2. 2. 2. 2. 2.]

# NumPy -> Tensor：共享内存
n = np.ones(5)
t = torch.from_numpy(n)
np.add(n, 1, out=n)
print(t)  # tensor([2., 2., 2., 2., 2.])
```

---

## 2. 数据加载：Dataset 与 DataLoader

> 官方章节：[Datasets & DataLoaders](https://docs.pytorch.org/tutorials/beginner/basics/data_tutorial.html)

### 2.1 加载内置数据集

**知识点**

- `Dataset` 保存样本与标签，支持 `dataset[i]` 单条访问。
- `DataLoader` 包装 `Dataset`，提供批处理、打乱、多进程加载。
- FashionMNIST：60,000 张训练图、10,000 张测试图；28×28 灰度图；10 个类别。
- 常用参数：`root` 存储路径、`train` 训练/测试集、`download` 是否自动下载、`transform` 特征变换、`target_transform` 标签变换。

**例程**

```python
import torch
from torchvision import datasets
from torchvision.transforms import v2

transform = v2.Compose([
    v2.ToImage(),
    v2.ToDtype(torch.float32, scale=True),
])

train_data = datasets.FashionMNIST(
    root="data", train=True, download=True, transform=transform
)
test_data = datasets.FashionMNIST(
    root="data", train=False, download=True, transform=transform
)

img, label = train_data[0]
print(len(train_data), img.shape, img.dtype, label)
# 60000 torch.Size([1, 28, 28]) torch.float32 9
```

### 2.2 自定义 Dataset

**知识点**

- 继承 `torch.utils.data.Dataset`，必须实现三个方法。
- `__init__`：初始化文件路径、读取标注、保存 transform（只执行一次）。
- `__len__`：返回样本总数。
- `__getitem__`：按索引读取单个样本，应用变换，返回 `(image, label)`。
- 假设 CSV 第 1 列为图片文件名、第 2 列为标签。

**例程**

```python
import os
import pandas as pd
import torch
from torch.utils.data import Dataset
from torchvision.io import decode_image

class CustomImageDataset(Dataset):
    def __init__(self, annotations_file, img_dir, transform=None, target_transform=None):
        self.img_labels = pd.read_csv(annotations_file)
        self.img_dir = img_dir
        self.transform = transform
        self.target_transform = target_transform

    def __len__(self):
        return len(self.img_labels)

    def __getitem__(self, idx):
        img_path = os.path.join(self.img_dir, self.img_labels.iloc[idx, 0])
        image = decode_image(img_path)
        label = int(self.img_labels.iloc[idx, 1])

        if self.transform:
            image = self.transform(image)
        if self.target_transform:
            label = self.target_transform(label)
        return image, label
```

### 2.3 DataLoader 批处理

**知识点**

- `DataLoader(dataset, batch_size, shuffle, num_workers, ...)` 返回可迭代对象。
- 训练集通常 `shuffle=True`，测试集通常 `shuffle=False`。
- 每次迭代返回一个 batch：`(features, labels)`。
- `next(iter(loader))` 可快速取出第一个 batch。
- `num_workers > 0` 可启用多进程数据加载，但 Windows/调试环境下需注意 `__main__` 保护。

**例程**

```python
from torch.utils.data import DataLoader

train_loader = DataLoader(train_data, batch_size=64, shuffle=True)
test_loader = DataLoader(test_data, batch_size=64, shuffle=False)

X, y = next(iter(train_loader))
print(X.shape, y.shape, y.dtype)
# torch.Size([64, 1, 28, 28]) torch.Size([64]) torch.int64
```

---

## 3. Transforms 数据变换

> 官方章节：[Transforms](https://docs.pytorch.org/tutorials/beginner/basics/transforms_tutorial.html)

### 3.1 图像特征变换

**知识点**

- Transform 是可调用对象，把原始数据转换为训练所需格式。
- `v2.Compose([...])`：按顺序组合多个变换。
- `v2.ToImage()`：把 PIL 图像或 NumPy 数组转为 `torchvision.tv_tensors.Image`。
- `v2.ToDtype(torch.float32, scale=True)`：转为 `float32`，并把像素值从 `[0, 255]` 缩放到 `[0, 1]`。
- 新版 v2 用 `ToImage + ToDtype` 两步替代旧版 `ToTensor`。

**例程**

```python
import torch
from torchvision import datasets
from torchvision.transforms import v2

transform = v2.Compose([
    v2.ToImage(),
    v2.ToDtype(torch.float32, scale=True),
])

dataset = datasets.FashionMNIST(
    root="data", train=True, download=True, transform=transform
)

image, label = dataset[0]
print(image.shape, image.dtype, image.min(), image.max())
# torch.Size([1, 28, 28]) torch.float32 tensor(0.) tensor(1.)
```

### 3.2 标签变换

**知识点**

- `target_transform` 接收标签并返回变换后的标签。
- `v2.Lambda(fn)` 可包装任意函数。
- 示例用 `F.one_hot` 把类别索引转为 10 维 one-hot 向量，并转 `float`。
- 注意：`nn.CrossEntropyLoss` 通常直接使用类别索引，不需要 one-hot；此处仅演示标签变换。

**例程**

```python
import torch
import torch.nn.functional as F
from torchvision import datasets
from torchvision.transforms import v2

target_transform = v2.Lambda(
    lambda y: F.one_hot(torch.tensor(y), num_classes=10).float()
)

dataset = datasets.FashionMNIST(
    root="data",
    train=True,
    download=True,
    transform=v2.Compose([
        v2.ToImage(),
        v2.ToDtype(torch.float32, scale=True),
    ]),
    target_transform=target_transform,
)

image, label = dataset[0]
print(label.shape, label.dtype)  # torch.Size([10]) torch.float32
```

---

## 4. 构建神经网络

> 官方章节：[Build Model](https://docs.pytorch.org/tutorials/beginner/basics/buildmodel_tutorial.html)

### 4.1 选择计算设备

**知识点**

- 优先使用可用的加速器（CUDA、MPS、XPU 等），否则回退到 CPU。
- 模型和输入数据必须在同一设备上，否则报错。

**例程**

```python
import torch

device = (
    torch.accelerator.current_accelerator().type
    if torch.accelerator.is_available()
    else "cpu"
)
print(f"Using {device} device")
```

### 4.2 定义 `nn.Module`

**知识点**

- 继承 `nn.Module`，在 `__init__` 中注册层，在 `forward` 中定义计算流程。
- `nn.Module` 会自动追踪注册为属性的层和参数。
- 使用 `model(X)` 而不是 `model.forward(X)`，这样会正确执行 hooks 等内部逻辑。
- 模型输出未归一化的 `logits`；需要概率时再经过 `Softmax`，预测类别用 `argmax`。

**例程**

```python
import torch
from torch import nn

class NeuralNetwork(nn.Module):
    def __init__(self):
        super().__init__()
        self.flatten = nn.Flatten()
        self.linear_relu_stack = nn.Sequential(
            nn.Linear(28 * 28, 512),
            nn.ReLU(),
            nn.Linear(512, 512),
            nn.ReLU(),
            nn.Linear(512, 10),
        )

    def forward(self, x):
        x = self.flatten(x)
        logits = self.linear_relu_stack(x)
        return logits

model = NeuralNetwork().to(device)

X = torch.rand(1, 28, 28, device=device)
logits = model(X)
probabilities = nn.Softmax(dim=1)(logits)
print(logits.shape)              # torch.Size([1, 10])
print(probabilities.argmax(1))   # 随机权重下类别索引不固定
```

### 4.3 常见层与 `Sequential`

**知识点**

- `nn.Flatten()`：保留 batch 维，把每张 `28×28` 图像展平为 784 维。
- `nn.Linear(in_features, out_features)`：线性变换 $y = xW^T + b$，内含可训练权重和偏置。
- `nn.ReLU()`：非线性激活，使多层网络能拟合复杂映射。
- `nn.Sequential(...)`：按定义顺序依次执行各层，适合简单前馈结构。
- `nn.Softmax(dim=1)`：把 logits 转为各类别概率，指定维度上的和为 1。

**例程**

```python
import torch
from torch import nn

x = torch.rand(3, 28, 28)

flatten = nn.Flatten()
flat = flatten(x)
print(flat.shape)  # (3, 784)

layer1 = nn.Linear(28 * 28, 20)
hidden = layer1(flat)
hidden = nn.ReLU()(hidden)
print(hidden.shape)  # (3, 20)

seq_modules = nn.Sequential(
    nn.Flatten(),
    nn.Linear(28 * 28, 20),
    nn.ReLU(),
    nn.Linear(20, 10),
)
logits = seq_modules(x)
probs = nn.Softmax(dim=1)(logits)
print(logits.shape, probs.sum(dim=1))
# torch.Size([3, 10])；每行概率和均为 1
```

### 4.4 查看模型参数

**知识点**

- `model.parameters()`：迭代模型注册的所有参数，常用于传给优化器。
- `model.named_parameters()`：同时拿到参数名和参数张量，便于调试。
- 参数默认 `requires_grad=True`。

**例程**

```python
for name, param in model.named_parameters():
    print(f"{name:30s} {tuple(param.shape)} requires_grad={param.requires_grad}")

print("参数总数:", sum(p.numel() for p in model.parameters()))
```

---

## 5. 自动求导 Autograd

> 官方章节：[Autograd](https://docs.pytorch.org/tutorials/beginner/basics/autogradqs_tutorial.html)

### 5.1 计算图与 `requires_grad`

**知识点**

- 训练神经网络依赖反向传播：先求损失对参数的梯度，再更新参数。
- 设置 `requires_grad=True` 后，PyTorch 会记录该张量参与的计算。
- 前向计算同时构建有向无环图（DAG）：节点是 `Function`，非叶张量的 `.grad_fn` 指向反向函数。
- 计算图是动态的，每次前向都会重建，因此模型中可以自由使用控制流。

**例程**

```python
import torch
import torch.nn.functional as F

x = torch.ones(5)                 # 输入
y = torch.zeros(3)                # 目标输出
w = torch.randn(5, 3, requires_grad=True)
b = torch.randn(3, requires_grad=True)

z = x @ w + b
loss = F.binary_cross_entropy_with_logits(z, y)

print(z.grad_fn)     # <AddBackward0 ...>
print(loss.grad_fn)  # <BinaryCrossEntropyWithLogitsBackward0 ...>
```

### 5.2 反向传播与梯度

**知识点**

- `loss.backward()` 从标量损失出发，按链式法则反向计算梯度。
- 梯度累积到**叶节点**的 `.grad` 属性中；非叶节点默认不保存 `.grad`。
- 同一计算图默认只能 `backward()` 一次；如需多次，传 `retain_graph=True`。
- 标量 `loss.backward()` 等价于 `loss.backward(torch.tensor(1.0))`。

**例程**

```python
loss.backward()

print(w.grad)  # 形状 (5, 3)
print(b.grad)  # 形状 (3,)
```

### 5.3 关闭梯度追踪

**知识点**

- `torch.no_grad()`：上下文内不构建计算图，适合评估和推理。
- `tensor.detach()`：返回一个与原张量共享数据、但脱离计算图的张量。
- 两者可加速前向计算、减少内存占用，也用于冻结部分参数。
- 注意：`model.eval()` 只切换 Dropout/BatchNorm 行为，**不会**关闭梯度；推理时应同时使用 `no_grad()`。

**例程**

```python
import torch

w = torch.randn(5, 3, requires_grad=True)
x = torch.ones(5)

z = x @ w
print(z.requires_grad)  # True

with torch.no_grad():
    z = x @ w
print(z.requires_grad)  # False

z_det = (x @ w).detach()
print(z_det.requires_grad)  # False
```

### 5.4 梯度累加与清零

**知识点**

- 反向传播会把新梯度**加到**叶节点已有的 `.grad` 上，而不是覆盖。
- 因此每次参数更新前必须清零：`optimizer.zero_grad()` 或 `tensor.grad.zero_()`。
- 在同一个图上多次反向传播需要 `retain_graph=True`；正常训练每轮都会重建图。

**例程**

```python
import torch

w = torch.randn(5, 3, requires_grad=True)
x = torch.ones(5)

loss = (x @ w).sum()
loss.backward(retain_graph=True)
g1 = w.grad.clone()

loss.backward(retain_graph=True)
print(g1[0, 0].item(), w.grad[0, 0].item())  # 1.0 2.0，第二次发生累加

w.grad.zero_()  # 手动清零
```

### 5.5 非标量输出的反向传播（Jacobian 乘积）

**知识点**

- 若函数输出是向量/矩阵，`backward(v)` 计算的是梯度向量 $v$ 与雅可比矩阵乘积，而不是完整雅可比矩阵。
- 传入的 `v` 必须与输出同形状；标量损失可省略该参数。

**例程**

```python
import torch

inp = torch.eye(4, 5, requires_grad=True)
out = (inp + 1).pow(2).t()

out.backward(torch.ones_like(out))
print(inp.grad)  # 形状 (4, 5)
```

---

## 6. 优化模型参数（训练与评估）

> 官方章节：[Optimization](https://docs.pytorch.org/tutorials/beginner/basics/optimization_tutorial.html)

### 6.1 超参数、损失函数与优化器

**知识点**

- `epochs`：遍历数据集的轮数；`batch_size`：每次参数更新使用的样本数；`learning_rate`：参数更新步长。
- 常用损失：`MSELoss`（回归）、`NLLLoss` / `CrossEntropyLoss`（分类）。`CrossEntropyLoss` 内部包含 `LogSoftmax + NLLLoss`，应直接接收 logits。
- `torch.optim.SGD(model.parameters(), lr=...)`：注册待优化参数及学习率；也可换成 Adam、RMSprop 等。
- 学习率过小收敛慢，过大可能振荡甚至发散。

**例程**

```python
import torch
from torch import nn

learning_rate = 1e-3
batch_size = 64
epochs = 5

loss_fn = nn.CrossEntropyLoss()
optimizer = torch.optim.SGD(model.parameters(), lr=learning_rate)
```

### 6.2 训练循环

**知识点**

- 每个 batch 按顺序执行：前向 → 计算 loss → `zero_grad()` → `backward()` → `step()`。
- `model.train()` 启用训练模式，保证 Dropout、BatchNorm 行为正确。
- 输入和模型必须在同一设备。
- `optimizer.zero_grad()` 必须在 `backward()` 之前，否则本次梯度会叠加到旧梯度上。

**例程**

```python
def train_loop(dataloader, model, loss_fn, optimizer):
    model.train()
    for X, y in dataloader:
        X, y = X.to(device), y.to(device)

        pred = model(X)
        loss = loss_fn(pred, y)

        optimizer.zero_grad()  # 清零旧梯度
        loss.backward()        # 反向传播
        optimizer.step()       # 更新参数
```

### 6.3 评估循环

**知识点**

- `model.eval()` 切换到评估模式。
- 配合 `torch.no_grad()` 不构建计算图，节省内存并加速。
- `pred.argmax(1)` 取每个样本概率最大类别的索引。
- 评估阶段不调用 `optimizer.step()`，也不更新参数。

**例程**

```python
def test_loop(dataloader, model, loss_fn):
    model.eval()
    total_loss, correct = 0.0, 0
    total = len(dataloader.dataset)

    with torch.no_grad():
        for X, y in dataloader:
            X, y = X.to(device), y.to(device)
            pred = model(X)
            total_loss += loss_fn(pred, y).item()
            correct += (pred.argmax(1) == y).sum().item()

    avg_loss = total_loss / len(dataloader)
    accuracy = correct / total
    return avg_loss, accuracy
```

### 6.4 多轮训练

**知识点**

- 每个 epoch 先训练、再评估；观察 loss 是否下降、accuracy 是否上升。
- 训练集用于更新参数，测试/验证集只用于评估泛化效果。
- 真实项目中通常还要保存最佳模型、早停、学习率调度等。

**例程**

```python
for t in range(epochs):
    train_loop(train_loader, model, loss_fn, optimizer)
    avg_loss, acc = test_loop(test_loader, model, loss_fn)
    print(f"Epoch {t + 1}: avg_loss={avg_loss:.4f}, accuracy={acc:.2%}")
```

---

## 7. 保存与加载模型

> 官方章节：[Save & Load Model](https://docs.pytorch.org/tutorials/beginner/basics/saveloadrun_tutorial.html)

### 7.1 保存/加载 `state_dict`（推荐）

**知识点**

- `model.state_dict()` 是模型参数（及缓冲区）的字典，如 `linear.weight`、`linear.bias`。
- 加载前必须创建**相同结构**的模型实例。
- 用 `weights_only=True` 加载权重更安全，推荐作为默认做法。
- 加载后推理前调用 `model.eval()`。

**例程**

```python
import torch

torch.save(model.state_dict(), "model_weights.pth")

model2 = NeuralNetwork().to(device)
state = torch.load("model_weights.pth", map_location=device, weights_only=True)
model2.load_state_dict(state)
model2.eval()
```

### 7.2 保存/加载整个模型

**知识点**

- `torch.save(model, path)` 同时保存结构和参数，但底层依赖 Python `pickle`。
- 加载时需要能导入原始模型类定义，且 `weights_only=False` 存在安全风险。
- 因此生产/迁移场景优先保存 `state_dict`，而不是整个模型对象。

**例程**

```python
import torch

torch.save(model, "model.pth")

model3 = torch.load("model.pth", weights_only=False)
model3.eval()
```

### 7.3 单样本推理

**知识点**

- 推理前执行 `model.eval()` 与 `torch.no_grad()`。
- 单张图像需补齐 batch 维：`x.unsqueeze(0)`。
- `argmax` 得到类别索引，`.item()` 转为 Python 整数，再用类别列表映射名称。

**例程**

```python
model.eval()
x, y = test_data[0]

with torch.no_grad():
    logits = model(x.unsqueeze(0).to(device))
    pred = logits.argmax(1).item()

classes = [
    "T-shirt/top", "Trouser", "Pullover", "Dress", "Coat",
    "Sandal", "Shirt", "Sneaker", "Bag", "Ankle boot",
]
print(f"Predicted: {classes[pred]}, Actual: {classes[y]}")
```

---

## 8. 端到端最小模板

以下脚本可直接运行，串联数据加载、模型、训练、评估、保存与推理。

```python
import torch
from torch import nn
from torch.utils.data import DataLoader
from torchvision import datasets
from torchvision.transforms import v2

device = (
    torch.accelerator.current_accelerator().type
    if torch.accelerator.is_available()
    else "cpu"
)

transform = v2.Compose([
    v2.ToImage(),
    v2.ToDtype(torch.float32, scale=True),
])

train_data = datasets.FashionMNIST(
    root="data", train=True, download=True, transform=transform
)
test_data = datasets.FashionMNIST(
    root="data", train=False, download=True, transform=transform
)

train_loader = DataLoader(train_data, batch_size=64, shuffle=True)
test_loader = DataLoader(test_data, batch_size=64)


class NeuralNetwork(nn.Module):
    def __init__(self):
        super().__init__()
        self.flatten = nn.Flatten()
        self.layers = nn.Sequential(
            nn.Linear(28 * 28, 512),
            nn.ReLU(),
            nn.Linear(512, 512),
            nn.ReLU(),
            nn.Linear(512, 10),
        )

    def forward(self, x):
        return self.layers(self.flatten(x))


model = NeuralNetwork().to(device)
loss_fn = nn.CrossEntropyLoss()
optimizer = torch.optim.SGD(model.parameters(), lr=1e-3)

for epoch in range(5):
    model.train()
    for X, y in train_loader:
        X, y = X.to(device), y.to(device)
        loss = loss_fn(model(X), y)

        optimizer.zero_grad()
        loss.backward()
        optimizer.step()

    model.eval()
    correct = 0
    with torch.no_grad():
        for X, y in test_loader:
            X, y = X.to(device), y.to(device)
            correct += (model(X).argmax(1) == y).sum().item()
    print(f"Epoch {epoch + 1}: accuracy={correct / len(test_data):.2%}")

torch.save(model.state_dict(), "fashion_mnist.pth")

# 重新加载并推理
model = NeuralNetwork().to(device)
model.load_state_dict(
    torch.load("fashion_mnist.pth", map_location=device, weights_only=True)
)
model.eval()

classes = [
    "T-shirt/top", "Trouser", "Pullover", "Dress", "Coat",
    "Sandal", "Shirt", "Sneaker", "Bag", "Ankle boot",
]
x, y = test_data[0]
with torch.no_grad():
    pred = model(x.unsqueeze(0).to(device)).argmax(1).item()
print(f"Predicted: {classes[pred]}, Actual: {classes[y]}")
```

---

## 9. 高频易错点

- **忘记 `optimizer.zero_grad()`**：梯度会跨 batch 累加，更新方向错误。
- **训练时忘记 `model.train()`**：Dropout、BatchNorm 行为不正确。
- **评估时只写 `model.eval()`**：它不关闭梯度；还需 `torch.no_grad()`。
- **给 `CrossEntropyLoss` 额外套 `Softmax`**：它已内含 `LogSoftmax`，应直接传 logits。
- **模型与输入设备不一致**：`model.to(device)` 后，输入也要 `.to(device)`。
- **加载权重时结构不一致**：`load_state_dict` 前必须构建相同网络；优先用 `weights_only=True`。
- **混淆 `cat` 与 `stack`**：`cat` 沿已有维度拼接，`stack` 新增维度。

---

**版本说明**：上述代码按 PyTorch 2.16 写法。若旧版本没有 `torch.accelerator`，可将设备选择替换为：

```python
device = "cuda" if torch.cuda.is_available() else "cpu"
```
